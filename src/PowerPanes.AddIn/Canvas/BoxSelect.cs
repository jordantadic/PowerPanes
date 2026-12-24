using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

namespace PowerPanes.AddIn.Canvas
{
    /// <summary>
    /// PowerSelect: hold ~ and drag to rubber-band a selection, whatever is underneath
    /// the pointer. Hold Ctrl as well to add to what is already selected. Named by the
    /// owner 2026-11-27.
    ///
    /// WHAT POWERPOINT DOES, MEASURED. A drag that starts over a shape grabs that
    /// shape. On an unlocked one it moves it; on a LOCKED one it selects it and then
    /// refuses to move it -- so the gesture is consumed and you get the locked shape
    /// selected and nothing else. A slide with a locked background therefore has no
    /// reachable empty canvas at all, and a box selection becomes impossible without
    /// first unlocking the thing you locked on purpose.
    ///
    /// POWERPOINT HAS NO BUILT-IN ANSWER, and that was worth checking before writing a
    /// rival. There is a real ObjectsSelect command -- "Select Objects: select objects
    /// including ink, shapes, and text areas" -- but GetPressedMso("ObjectsSelect")
    /// answers True BEFORE anything is executed: it is the ordinary arrow pointer, not
    /// a mode. Turning it on changed nothing; the drag still took the locked shape.
    ///
    /// WHY A KEY AT ALL, when the problem is only locked shapes. To do without one,
    /// this would have to own EVERY mouse-down on the canvas and decide, before
    /// PowerPoint sees it, whether to pass it through -- which means reimplementing
    /// PowerPoint's hit testing. Not just outlines (the corner of a circle's bounding
    /// box is empty canvas, not a hit) but the RESIZE AND ROTATE HANDLES, which sit
    /// outside a shape's bounds: a drag beginning on one would read as empty canvas and
    /// rubber-band instead of resizing. Text carets, connectors, tables, charts and ink
    /// all have their own rules too, and any bug in the middle of that leaves PowerPoint
    /// unclickable. A key is what keeps this out of the way the rest of the time.
    ///
    /// WHY A BARE KEY AND NOT A MODIFIER. PowerPoint uses all three modifiers during a
    /// drag -- Ctrl duplicates, Shift constrains, Alt turns off snapping -- so
    /// Ctrl+drag, Shift+drag, Alt+drag and their pairs are all real gestures already.
    /// A held key with no modifier collides with none of them.
    ///
    /// ~ IS VK_OEM_3, AND IT IS CLAIMED TWICE. The character is Shift+backtick, so
    /// somebody reaching for "the tilde key" may well be holding Shift when it goes
    /// down -- and a hotkey registered with no modifiers does not fire then. Both are
    /// registered, and Shift is deliberately NOT in the list of modifiers that stand
    /// the key down. (It is the key left of 1 on a US layout. Elsewhere VK_OEM_3 is a
    /// different key in the same place, which is the part that matters for a gesture.)
    ///
    /// A TAP OF ~ STILL TYPES A ~. The key is swallowed on the press, because there is
    /// no way to know yet whether a drag is coming. If it comes back up and no drag
    /// happened, it is replayed with keybd_event -- and because the replay is the same
    /// virtual key, whatever Shift was doing at the time still applies, so a tilde
    /// arrives as a tilde. That is a deliberate improvement on the pan, which swallows
    /// its spacebar unconditionally and loses it; the pan can afford to because a space
    /// is not how anybody starts a word.
    ///
    /// The mouse is taken by a window, not a hook, for all the reasons in PanOverlay.
    /// </summary>
    internal sealed class BoxSelect : IDisposable
    {
        /// <summary>VK_OEM_3: the ~ / backtick key, left of 1 on a US layout.</summary>
        private const int VkTilde = 0xC0;

        private const int VkEscape = 0x1B;

        /// <summary>Its scan code, for replaying a press that came to nothing.</summary>
        private const byte ScanTilde = 0x29;

        private const int VkControl = 0x11, VkMenu = 0x12;
        private const int VkLWin = 0x5B, VkRWin = 0x5C;

        private const int HotkeyId = 0xBEE3;
        private const int HotkeyShiftId = 0xBEE4;
        private const int HotkeyCtrlId = 0xBEE5;
        private const int HotkeyCtrlShiftId = 0xBEE6;
        private const int WatchMs = 40;

        /// <summary>
        /// A drag shorter than this on both axes is a click that wandered, not a box.
        /// It leaves the selection alone rather than clearing it.
        /// </summary>
        private const int MinDrag = 4;

        /// <summary>
        /// How long to keep off the key after replaying one, so the replay is not
        /// caught by our own claim. keybd_event is asynchronous, and re-claiming on the
        /// next 40ms tick was close enough to the post to swallow it.
        /// </summary>
        private const int StandDownMs = 200;

        /// <summary>
        /// The one PowerSelect, so the button in the PowerLayers pane can reach it.
        /// There is a single BoxSelect per add-in, created by Connect, so this is the
        /// whole of the "which one" question -- unlike the panes, which exist per
        /// document window.
        /// </summary>
        internal static BoxSelect Current;

        private readonly Timer _watch;
        private HotkeyWindow _hotkeyWindow;
        private BoxOverlay _overlay;
        private Marquee _marquee;
        private dynamic _application;

        private bool _registered;
        private bool _registrationFailed;
        private bool _armed;
        private bool _dragged;

        /// <summary>
        /// Armed by the button rather than by holding the key, which means nothing is
        /// being held down to tell us when to stop. It therefore lasts for exactly ONE
        /// drag and then puts itself away.
        ///
        /// A STICKY MODE WAS CONSIDERED AND REJECTED (owner agreed, 2026-11-27): it
        /// would change what an ordinary drag does, so forgetting to turn it off breaks
        /// dragging shapes -- the very thing the pointer is for. One drag costs nothing
        /// to remember.
        /// </summary>
        private bool _oneShot;

        /// <summary>
        /// Whether the button-armed state is live, so the button can stay lit until the
        /// drag happens. Read from the pane's own 300ms poll rather than pushed, because
        /// there is one BoxSelect and a pane per document window.
        /// </summary>
        internal bool OneShotArmed { get { return _oneShot && _armed; } }
        private bool _declined;
        private int _standDownUntil;

        private Rectangle _canvas;

        // The view transform, read fresh at the start of each drag.
        private double _originX, _originY, _scaleX = 1, _scaleY = 1;
        private bool _transformed;

        private static readonly bool Chatty = ReadChatty();

        private static bool ReadChatty()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"Software\PowerPanes\Panes"))
                {
                    if (key == null) return false;
                    object value = key.GetValue("PanLog");
                    return value != null && Convert.ToInt32(value) != 0;
                }
            }
            catch { return false; }
        }

        private static void Trace(string what)
        {
            if (Chatty) Log.Write("box: " + what);
        }

        internal BoxSelect()
        {
            _watch = new Timer { Interval = WatchMs };
            _watch.Tick += delegate { Poll(); };
        }

        internal void Attach(object application)
        {
            _application = application;
            try
            {
                _hotkeyWindow = new HotkeyWindow();
                _hotkeyWindow.Pressed = delegate (int id)
                {
                    if (id == HotkeyId || id == HotkeyShiftId
                        || id == HotkeyCtrlId || id == HotkeyCtrlShiftId) OnHotkey();
                };
            }
            catch (Exception ex) { Log.Error("creating the box-select hotkey window", ex); }
            Current = this;
            _watch.Start();
            Log.Write("PowerSelect watching for ~");
        }

        public void Dispose()
        {
            try { _watch.Stop(); _watch.Dispose(); } catch { }
            Release();
            if (_hotkeyWindow != null) { try { _hotkeyWindow.Dispose(); } catch { } _hotkeyWindow = null; }
            Disarm(false);
            if (_marquee != null) { try { _marquee.Dispose(); } catch { } _marquee = null; }
            if (_overlay != null) { try { _overlay.Dispose(); } catch { } _overlay = null; }
            _application = null;
        }

        // ---------------- holding the key ----------------

        private void Claim()
        {
            if (_registered || _registrationFailed || _hotkeyWindow == null) return;

            // EVERY COMBINATION THAT COUNTS AS THE SAME GESTURE, because RegisterHotKey
            // fires only for the EXACT modifier state. ~ is Shift+backtick, so a bare
            // registration does not fire when Shift is held and one with Shift does not
            // fire when it is not -- either alone works often enough to look right and
            // fail at the keyboard. Ctrl is the add-to-selection modifier, and it has to
            // be registered too or holding it would simply stop the gesture arming.
            bool bare = _hotkeyWindow.Claim(HotkeyId, 0, VkTilde);
            bool shifted = _hotkeyWindow.Claim(HotkeyShiftId, HotkeyWindow.ModShift, VkTilde);
            bool ctrl = _hotkeyWindow.Claim(HotkeyCtrlId, HotkeyWindow.ModControl, VkTilde);
            bool both = _hotkeyWindow.Claim(HotkeyCtrlShiftId,
                                            HotkeyWindow.ModControl | HotkeyWindow.ModShift, VkTilde);
            if (bare || shifted || ctrl || both) { _registered = true; return; }

            // Said once. The timer would otherwise retry every 40ms and fill the log.
            _registrationFailed = true;
            Log.Write("PowerSelect could not claim ~, error " + _hotkeyWindow.LastError
                      + " -- PowerPick is off");
        }

        private void Release()
        {
            if (!_registered || _hotkeyWindow == null) return;
            _hotkeyWindow.Release(HotkeyId);
            _hotkeyWindow.Release(HotkeyShiftId);
            _hotkeyWindow.Release(HotkeyCtrlId);
            _hotkeyWindow.Release(HotkeyCtrlShiftId);
            _registered = false;
        }

        private void OnHotkey()
        {
            if (_armed) return;

            // The COM questions, asked in the message handler where the answer is
            // current by definition rather than on the timer, where it can go stale
            // between the claim and the press. PowerPan learned that the hard way.
            string why = WhyNot();
            if (why == null) { Trace("~ taken"); Arm(); return; }

            Trace("not box selecting -- " + why + " -- handing ~ back");
            Replay();
        }

        /// <summary>
        /// The COM questions. Only asked on a press, so they cost nothing while nobody
        /// is selecting.
        /// </summary>
        private string WhyNot()
        {
            try
            {
                dynamic window = _application.ActiveWindow;
                if (window == null) return "there is no active window";

                // ppViewNormal and ppViewSlide are the two that show a slide to drag on.
                int view = (int)window.ViewType;
                if (view != 1 && view != 9) return "the view is " + view;

                // ppSelectionText: the caret is in a shape, so a ~ is a ~.
                if ((int)window.Selection.Type == 3) return "the caret is in text";

                return CanvasWindow.EnsureSlidePane(window);
            }
            catch (Exception ex)
            {
                // No document open, a dialog up, a slide show running. All ordinary and
                // all meaning no.
                return "PowerPoint refused the question: " + ex.Message;
            }
        }

        /// <summary>
        /// Gives the key back to PowerPoint. The registration goes first, or the
        /// replayed keystroke comes straight back to us as another hotkey.
        ///
        /// Shift is NOT synthesised here. Replaying the same virtual key lets whatever
        /// the keyboard is actually doing decide the character, so a tilde stays a
        /// tilde and a backtick stays a backtick.
        /// </summary>
        private void Replay()
        {
            _declined = true;
            _standDownUntil = Environment.TickCount + StandDownMs;
            Release();
            try
            {
                keybd_event(VkTilde, ScanTilde, 0, IntPtr.Zero);
                keybd_event(VkTilde, ScanTilde, KeyEventKeyUp, IntPtr.Zero);
            }
            catch (Exception ex) { Log.Error("handing ~ back", ex); }
        }

        private const uint KeyEventKeyUp = 0x0002;

        [DllImport("user32.dll")]
        private static extern void keybd_event(byte key, byte scan, uint flags, IntPtr extra);

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int key);

        private static bool Down(int key) { return (GetAsyncKeyState(key) & 0x8000) != 0; }

        /// <summary>
        /// Whether the key should currently belong to the box select. Cheap Win32 only
        /// -- this runs on every tick, so no COM here.
        /// </summary>
        private bool WantKey()
        {
            if (_application == null || _registrationFailed) return false;

            // NEITHER SHIFT NOR CTRL IS IN THIS LIST, unlike the pan's. ~ IS
            // Shift+backtick, so standing down whenever Shift is held would turn the
            // gesture off exactly when somebody types the character it is named after;
            // and Ctrl is the add-to-selection modifier, so standing down for it would
            // make the thing it is there to do impossible. Alt and the Windows key
            // still stand it down -- Alt+key reaches the ribbon.
            if (Down(VkMenu) || Down(VkLWin) || Down(VkRWin))
                return false;

            if (_declined) return false;
            if (unchecked(Environment.TickCount - _standDownUntil) < 0) return false;
            if (!CanvasWindow.InFront()) return false;

            // A ~ typed into one of our own boxes is a ~. Every editable control in the
            // panes is a real TextBox, which makes this the exact test -- asking only
            // whether focus is in our assembly refused to arm anywhere in a pane.
            if (Control.FromHandle(CanvasWindow.Focused()) is TextBoxBase) return false;

            return _canvas.Contains(Cursor.Position);
        }

        // ---------------- the timer ----------------

        private void Poll()
        {
            if (_armed)
            {
                // ARMED BY THE BUTTON: there is no key being held to end it, so it ends
                // on the drag (see OnFinished), on Escape, or if PowerPoint goes away.
                if (_oneShot)
                {
                    if (!CanvasWindow.InFront() || Down(VkEscape))
                    {
                        _oneShot = false;
                        Trace("one-shot canceled");
                        Disarm(false);
                    }
                    return;
                }

                // The claim is held for the whole hold, so the auto-repeat goes with it.
                // Release is noticed here: MOD_NOREPEAT means one message per press and
                // there is no key-up message at all.
                if (!CanvasWindow.InFront() || !Down(VkTilde)) Disarm(true);
                return;
            }

            if (_declined && !Down(VkTilde)) _declined = false;

            Rectangle area;
            if (CanvasWindow.InFront() && CanvasWindow.TrySlideArea(out area))
            {
                _canvas = area;

                // Once, on the first tick that finds PowerPoint in front -- which is
                // always long before anybody presses the key.
                if (_overlay == null) Warm();
            }

            bool want = WantKey();
            if (!want) { if (_registered) Release(); return; }
            if (_registered) return;

            Claim();
            if (!_registered || !Down(VkTilde)) return;

            // THE KEY WENT DOWN BEFORE WE OWNED IT, and RegisterHotKey only fires on a
            // fresh press, so this one would be lost. Holding the key and then moving
            // onto the slide is how a drawing program behaves and has to work.
            if (WhyNot() == null) { Trace("~ was already down on arrival"); Arm(); return; }

            // Not ours after all. Stand down rather than replay: PowerPoint already got
            // this press when it happened.
            _declined = true;
            Release();
        }

        /// <summary>
        /// Creates the three windows and forces their handles into existence, BEFORE
        /// anybody reaches for the key.
        ///
        /// THE FIRST BOX SELECT OF A SESSION USED TO BE LOST, and it did not fail
        /// quietly. Building a Form and showing it costs long enough that the press and
        /// the start of the drag can both happen first: the overlay armed, the
        /// mouse-down went to PowerPoint instead, the hold ended with no drag, and the
        /// key was replayed -- typing a backtick into whatever was selected and leaving
        /// the caret in text, which then refused the NEXT gesture too. The trace reads
        /// "armed" and then "tapped, not dragged" two seconds later, with no drag
        /// between them.
        ///
        /// Every gesture after the first worked, which is exactly what makes this the
        /// kind of bug that survives being used and liked.
        /// </summary>
        private void Warm()
        {
            if (_overlay == null)
            {
                _overlay = new BoxOverlay();
                _overlay.Started += OnStarted;
                _overlay.Dragged += OnDragged;
                _overlay.Finished += OnFinished;
                try { IntPtr ignored = _overlay.Handle; } catch { }
            }
            if (_marquee == null)
            {
                _marquee = new Marquee();
                _marquee.Warm();
            }
        }

        /// <summary>
        /// Arms for exactly one drag, from the button rather than the key. Returns the
        /// reason it could not, or null.
        /// </summary>
        internal string ArmOnce()
        {
            if (_armed) return null;          // already going; nothing to say
            string why = WhyNot();
            if (why != null) { Log.Write("PowerSelect: not arming -- " + why); return why; }

            _oneShot = true;
            Arm();
            if (!_armed) { _oneShot = false; return "the slide area could not be found"; }
            Log.Write("PowerSelect: armed for one drag from the button");
            return null;
        }

        private void Arm()
        {
            if (_canvas.Width < 80 || _canvas.Height < 80)
            {
                Rectangle area;
                if (!CanvasWindow.TrySlideArea(out area)) { Trace("no slide area -- not arming"); return; }
                _canvas = area;
            }

            Warm();

            _dragged = false;
            _transformed = false;
            _overlay.Bounds = _canvas;
            _overlay.Show();
            _armed = true;
            Trace("armed over " + _overlay.Bounds);
        }

        /// <summary>
        /// Takes the windows down. Replays the key when the hold produced no drag at
        /// all, so a tap of ~ types a ~ exactly as it used to.
        /// </summary>
        private void Disarm(bool replayIfUnused)
        {
            bool unused = _armed && !_dragged;
            _armed = false;

            if (_marquee != null) { try { _marquee.Hide(); } catch { } }
            if (_overlay != null)
            {
                try { _overlay.Stop(); _overlay.Hide(); }
                catch (Exception ex) { Log.Error("hiding the box overlay", ex); }
            }

            if (replayIfUnused && unused) { Trace("~ tapped, not dragged -- replaying it"); Replay(); return; }
            Release();
        }

        // ---------------- the drag ----------------

        private void OnStarted(Point where)
        {
            _dragged = true;
            _transformed = false;
            try
            {
                dynamic window = _application.ActiveWindow;
                _originX = Pixels(delegate { return window.PointsToScreenPixelsX(0); });
                _originY = Pixels(delegate { return window.PointsToScreenPixelsY(0); });
                _scaleX = (Pixels(delegate { return window.PointsToScreenPixelsX(100); }) - _originX) / 100.0;
                _scaleY = (Pixels(delegate { return window.PointsToScreenPixelsY(100); }) - _originY) / 100.0;
                if (Math.Abs(_scaleX) < 0.001) _scaleX = 1;
                if (Math.Abs(_scaleY) < 0.001) _scaleY = 1;
                _transformed = true;
            }
            catch (Exception ex) { Log.Error("reading the view transform for a box select", ex); }
        }

        private void OnDragged(Rectangle screen)
        {
            if (_marquee != null) _marquee.Frame(screen);
        }

        private void OnFinished(Rectangle screen)
        {
            if (_marquee != null) { try { _marquee.Hide(); } catch { } }

            // One drag was the whole promise. Put it away before the selection is made,
            // so the overlay is gone by the time the shapes light up.
            if (_oneShot) { _oneShot = false; Disarm(false); }
            if (screen.Width < MinDrag && screen.Height < MinDrag)
            {
                Trace("too small to be a box -- leaving the selection alone");
                return;
            }

            // CTRL IS READ HERE, AT THE RELEASE, not at the press. It is the moment the
            // selection is actually decided, and it lets the modifier be added part way
            // through a drag that began without it -- which is how it gets used, since
            // you often only realise you wanted to keep the last lot once you see what
            // this one caught.
            try { SelectWithin(screen, Down(VkControl)); }
            catch (Exception ex) { Log.Error("selecting inside the box", ex); }
        }

        /// <summary>
        /// Selects every top-level shape wholly inside the rectangle.
        ///
        /// FULL ENCLOSURE, which is PowerPoint's own rule for a marquee -- touching is
        /// not enough. LOCKED SHAPES ARE SKIPPED, and that is the point of the feature
        /// rather than an omission: a locked background is exactly what the box is being
        /// dragged across, and a range that contains a locked shape cannot be moved at
        /// all, so including it would hand back a selection that throws on the first
        /// nudge. Hidden shapes are skipped because PowerPoint cannot select them.
        ///
        /// WITH add, THE ENCLOSED SHAPES JOIN WHAT IS ALREADY SELECTED instead of
        /// replacing it, so several boxes build one selection. Two things follow from
        /// that and are deliberate: a box that encloses nothing does NOT clear the
        /// selection, because clearing is the opposite of adding; and extending uses
        /// Select(Replace:=false) one shape at a time rather than one Range, since a
        /// Range replaces whatever a range call is given.
        ///
        /// SHIFT IS NOT A SECOND WAY TO DO THIS. It is how the ~ character is typed, so
        /// giving it a meaning of its own here would make the gesture mean two things at
        /// once depending on how somebody reached for the key.
        /// </summary>
        private void SelectWithin(Rectangle screen, bool add)
        {
            if (!_transformed) { Trace("no view transform -- cannot select"); return; }

            dynamic window = _application.ActiveWindow;
            dynamic slide = window.View.Slide;
            dynamic shapes = slide.Shapes;
            int count = Convert.ToInt32(shapes.Count);

            var chosen = new List<object>();
            int locked = 0, hidden = 0;

            for (int i = 1; i <= count; i++)
            {
                dynamic shape = shapes.Item(i);

                if (Convert.ToInt32(shape.Visible) == 0) { hidden++; continue; }

                Rectangle bounds = OnScreen(shape);
                if (!screen.Contains(bounds)) continue;

                // Read AFTER the cheap geometry test, so a locked background that was
                // never in the box costs nothing to ignore.
                if (Convert.ToInt32(shape.Locked) != 0) { locked++; continue; }

                chosen.Add(i);
            }

            // Adding to nothing is the same as replacing it, and going through the
            // extend path with an empty selection is a needless way to find that out.
            bool extend = add && HasShapes(window);

            Log.Write(string.Format(
                "PowerSelect {0}x{1} at {2},{3}: {4} of {5} shapes enclosed{6}{7}{8}",
                screen.Width, screen.Height, screen.X, screen.Y, chosen.Count, count,
                locked > 0 ? ", " + locked + " locked skipped" : "",
                hidden > 0 ? ", " + hidden + " hidden skipped" : "",
                extend ? ", added to the selection" : ""));

            if (chosen.Count == 0)
            {
                // PowerPoint clears the selection when a marquee encloses nothing -- but
                // only when it is replacing one. A miss while adding must leave what is
                // already picked alone, or one stray box undoes the whole gesture.
                if (!extend) { try { window.Selection.Unselect(); } catch { } }
                return;
            }

            if (!extend)
            {
                try
                {
                    shapes.Range(chosen.ToArray()).Select(true);
                    return;
                }
                catch (Exception ex)
                {
                    Trace("Range(...).Select refused (" + ex.Message + ") -- selecting one at a time");
                }
            }

            // One at a time. Replace on the first ONLY when this box is replacing the
            // selection; when it is adding, every one of them extends. Every shape here
            // is top level, so this cannot cross a group boundary -- which is the one
            // thing that makes extending a selection fail.
            for (int n = 0; n < chosen.Count; n++)
            {
                try { shapes.Item(chosen[n]).Select(!extend && n == 0); }
                catch (Exception ex) { Log.Error("selecting shape " + chosen[n], ex); }
            }
        }

        /// <summary>
        /// Whether anything is selected that a new shape could be added to. A caret in
        /// text or a selected slide is not something to extend.
        /// </summary>
        private static bool HasShapes(dynamic window)
        {
            try { return Convert.ToInt32(window.Selection.Type) == 2; }
            catch { return false; }
        }

        /// <summary>
        /// A shape's bounding box in screen pixels.
        ///
        /// ROTATION IS TAKEN INTO ACCOUNT. Left/Top/Width/Height describe the shape
        /// UNROTATED, so a rotated shape's real extent on screen is wider and shorter
        /// than those four numbers say -- and a box test built on them would refuse a
        /// shape that is plainly inside the rectangle, or take one that pokes out of it.
        /// </summary>
        private Rectangle OnScreen(dynamic shape)
        {
            double left = Convert.ToDouble(shape.Left);
            double top = Convert.ToDouble(shape.Top);
            double width = Convert.ToDouble(shape.Width);
            double height = Convert.ToDouble(shape.Height);

            double rotation = 0;
            try { rotation = Convert.ToDouble(shape.Rotation); } catch { }

            double halfW = width / 2, halfH = height / 2;
            if (Math.Abs(rotation % 180) > 0.01)
            {
                double radians = rotation * Math.PI / 180.0;
                double cos = Math.Abs(Math.Cos(radians)), sin = Math.Abs(Math.Sin(radians));
                double spanX = halfW * cos + halfH * sin;
                double spanY = halfW * sin + halfH * cos;
                halfW = spanX;
                halfH = spanY;
            }

            double centerX = left + width / 2, centerY = top + height / 2;
            double x1 = _originX + (centerX - halfW) * _scaleX;
            double y1 = _originY + (centerY - halfH) * _scaleY;
            double x2 = _originX + (centerX + halfW) * _scaleX;
            double y2 = _originY + (centerY + halfH) * _scaleY;

            return Rectangle.FromLTRB((int)Math.Floor(x1), (int)Math.Floor(y1),
                                      (int)Math.Ceiling(x2), (int)Math.Ceiling(y2));
        }

        /// <summary>
        /// PointsToScreenPixels answers a whole number of pixels, but which numeric type
        /// crosses IDispatch is not something to bet a cast on.
        /// </summary>
        private static double Pixels(Func<object> read)
        {
            object value = read();
            return value == null ? 0 : Convert.ToDouble(value);
        }
    }
}
