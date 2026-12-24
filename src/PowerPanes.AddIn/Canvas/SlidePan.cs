using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

namespace PowerPanes.AddIn.Canvas
{
    /// <summary>
    /// PowerPan: hold the spacebar and drag to pan the slide, the way every drawing
    /// program has done it since Photoshop and PowerPoint never has. Named by the owner
    /// 2026-11-27, once it finally worked.
    ///
    /// THE SPACEBAR HAS TO BE SWALLOWED, and finding that out cost a real bug. This
    /// watched the key with GetAsyncKeyState and deliberately installed no hook, on the
    /// reasoning that PowerPoint does nothing with a space unless the caret is already
    /// in text. THAT IS WRONG. With a shape merely SELECTED, a space puts PowerPoint
    /// into text-edit mode and types into the shape -- and holding the key down, which
    /// is the whole gesture, auto-repeats. The result was spaces poured into whatever
    /// was selected while the view did not move. Observing a key does not stop it.
    ///
    /// IT IS SUPPRESSED WITH RegisterHotKey, NOT WITH A HOOK. A WH_KEYBOARD_LL hook was
    /// tried first and does not work here: SetWindowsHookEx returns a valid handle
    /// inside PowerPoint and the callback is then NEVER CALLED -- measured, with an
    /// unconditional log line on entry and three real keystrokes, zero invocations.
    /// Do not spend another evening on it. RegisterHotKey is the documented way to take
    /// a key away from whatever would otherwise receive it, and it is deterministic.
    ///
    /// THE HOTKEY IS HELD ONLY WHILE A PAN WOULD BE PLAUSIBLE -- PowerPoint frontmost,
    /// the pointer over the slide area, focus not in one of our own boxes. A bare space
    /// registered globally would otherwise take the key from every other application,
    /// so the registration is granted and withdrawn by the 40ms timer as the pointer
    /// moves, and MOD_NOREPEAT keeps one press from arriving many times. If something
    /// else already owns the space, registration fails, the pan quietly does not arm,
    /// and nothing is broken for anyone.
    ///
    /// CLAIM CHEAPLY, DECIDE LATE, AND GIVE THE KEY BACK IF THE ANSWER IS NO. The first
    /// build asked the expensive questions -- which view, is the caret in text -- on the
    /// TIMER, and refused to claim the key until that answer was under 600ms old. That
    /// made arming a race, and the owner saw it immediately: "sometimes the cursor is an
    /// arrow and the pan does not work, sometimes it is a crosshair and it does". The
    /// crosshair is the overlay's own SizeAll cursor, so a plain arrow meant the overlay
    /// had never appeared -- the key press had simply beaten the timer to the claim.
    ///
    /// So the claim now rests on cheap Win32 alone, which cannot go stale, and the COM
    /// questions are asked in the message handler where the answer is current by
    /// definition. When they say no, the space is REPLAYED with keybd_event so nothing
    /// the owner typed is lost, and the key is stood down until it is physically
    /// released -- otherwise the auto-repeat would be swallowed by a claim we had just
    /// decided we did not want.
    ///
    /// The mouse is still not hooked. A stuck mouse hook swallows clicks across the
    /// whole desktop and cannot even set the cursor, because SetCursor affects only the
    /// calling thread; a window on top has neither problem.
    ///
    /// SCROLLING THE CANVAS. The slide area has no scrollbars an add-in can drive: it
    /// has no child windows at all -- EnumChildWindows over the whole frame finds
    /// mdiClass and then nothing inside it -- and GetScrollInfo fails on every window in
    /// the tree. The only way in is DocumentWindow.ScrollIntoView, which scrolls the
    /// MINIMUM amount to bring a rectangle into view. Start = msoTrue is documented to
    /// put the rectangle at the top-left and measurably does not, so this never relies
    /// on it.
    ///
    /// READING WHERE THE VIEW IS. PointsToScreenPixelsX(0) is the screen pixel of slide
    /// x = 0, and the difference over 100 points is the scale. That is an exact readback
    /// of the view transform, which is what makes this a closed loop rather than a
    /// guess: every step asks for a position and measures what it got.
    /// </summary>
    internal sealed class SlidePan : IDisposable
    {
        private const int VkSpace = 0x20;
        private const int VkShift = 0x10, VkControl = 0x11, VkMenu = 0x12;
        private const int VkLWin = 0x5B, VkRWin = 0x5C;

        private const int WatchMs = 40;

        /// <summary>Milliseconds between scroll writes. Each one repaints the slide.</summary>
        private const int PanEveryMs = 25;

        /// <summary>Passes per step. One is normally enough once the canvas is measured.</summary>
        private const int MaxPasses = 3;

        /// <summary>
        /// How far outside the slide to aim when the view has to be driven to a scroll
        /// extreme. In points, and deliberately far past any real slide: the whole
        /// point is a target that cannot already be on screen.
        /// </summary>
        private const float Far = 9999f;

        private readonly Timer _watch;
        private PanOverlay _overlay;
        private HotkeyWindow _hotkeyWindow;
        private bool _registered;
        private bool _registrationFailed;
        private dynamic _application;

        private bool _armed;
        private int _lastPan;
        private bool _tracing;

        /// <summary>
        /// Set when a press was examined and turned down. The key is handed back and
        /// not claimed again until it is physically released, so the auto-repeat of a
        /// space the owner meant to type reaches PowerPoint untouched.
        /// </summary>
        private bool _declined;

        /// <summary>
        /// Whether to write what the pan is doing to the log. Off unless
        /// HKCU\Software\PowerPanes\Panes\PanLog is 1, because the alternative is a
        /// line in the log for every space anybody types.
        /// </summary>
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
            if (Chatty) Log.Write("pan: " + what);
        }

        // The view transform, read fresh at the start of each drag.
        private double _scaleX = 1, _scaleY = 1;
        private double _startOriginX, _startOriginY;

        /// <summary>
        /// The slide-area window on screen. This is what the overlay covers, and it is
        /// the ONLY rectangle here that is a screen rectangle -- see _pan.
        /// </summary>
        private Rectangle _rawCanvas;

        /// <summary>
        /// THE VIEWPORT AS ScrollIntoView RECKONS IT, which is NOT where the canvas is
        /// on screen. It is used to build the rectangle a scroll asks for and for
        /// nothing else.
        ///
        /// Treating it as a screen rectangle is what put the overlay in the wrong
        /// place twice. Measuring it means scrolling to the near corner and reading
        /// where slide (0,0) lands -- but a scroll stops at the SCROLL LIMIT, and the
        /// limit is set by the outermost CONTENT in the deck, not by the slide. In a
        /// deck whose shapes all sit on the slide the two coincide, which is why this
        /// looked right for so long. Measured on a deck with shapes parked off the
        /// slide: the limit put slide y=0 at screen 794 while the canvas really began
        /// at 200, so the rectangle came out 594px too low -- the owner's faint
        /// rectangle over the bottom third, with the pan cursor only inside it.
        ///
        /// It is still exactly the right thing for the ARITHMETIC, because the
        /// arithmetic speaks the same language ScrollIntoView does. Measured on that
        /// same deck: asking for shifts of 8 to 300 pixels, in both directions on both
        /// axes, moved the view by the requested amount to within 2 pixels.
        /// </summary>
        private Rectangle _pan;

        private bool _measured;
        private bool _canPan;
        private double _measuredAtScaleX, _measuredAtScaleY;

        /// <summary>
        /// WHICH SLIDE THE RECTANGLE WAS MEASURED ON. It has to be remembered because
        /// _pan is read off the SCROLL LIMITS, and the limits are set by the outermost
        /// content on the CURRENT slide -- so a slide with a shape parked off the
        /// canvas has limits hundreds of pixels away from one where everything sits on
        /// it. Measured on the owner's deck: the same window at the same zoom gave a
        /// top of 226 on slide 1 and 794 on slide 5.
        ///
        /// A stale position is not self-correcting. The seek loop recomputes its ask
        /// from this rectangle every pass, so the same error goes back in every time:
        /// the view lands a fixed distance from where the mouse asked and then tracks
        /// perfectly from there, which reads as the slide JUMPING once at the start of
        /// a drag.
        /// </summary>
        private int _measuredSlide = -1;

        internal SlidePan()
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
                _hotkeyWindow.Pressed = delegate (int id) { if (id == HotkeyId) OnHotkey(); };
            }
            catch (Exception ex) { Log.Error("creating the pan hotkey window", ex); }
            _watch.Start();
            Log.Write("PowerPan watching for the spacebar");
        }

        public void Dispose()
        {
            try { _watch.Stop(); _watch.Dispose(); } catch { }
            Release();
            if (_hotkeyWindow != null)
            {
                try { _hotkeyWindow.Dispose(); } catch { }
                _hotkeyWindow = null;
            }
            Disarm();
            if (_overlay != null) { try { _overlay.Dispose(); } catch { } _overlay = null; }
            _application = null;
        }

        // ---------------- holding the spacebar ----------------

        private const int HotkeyId = 0xBEEF;

        /// <summary>
        /// Takes the spacebar, so PowerPoint never sees it. Held only while a pan would
        /// be plausible -- see the class comment for why that matters.
        /// </summary>
        private void Claim()
        {
            if (_registered || _registrationFailed || _hotkeyWindow == null) return;
            if (_hotkeyWindow.Claim(HotkeyId, 0, VkSpace)) { _registered = true; return; }

            // Somebody else owns the space. Said once: the timer would otherwise try
            // every 40ms forever and fill the log.
            _registrationFailed = true;
            Log.Write("PowerPan could not claim the spacebar, error "
                      + _hotkeyWindow.LastError + " -- panning is off");
        }

        private void Release()
        {
            if (!_registered || _hotkeyWindow == null) return;
            _hotkeyWindow.Release(HotkeyId);
            _registered = false;
        }

        private void OnHotkey()
        {
            if (_armed) return;

            // The expensive questions, asked HERE rather than on the timer: in a message
            // handler the answer is current by definition, and there is no race with the
            // key press to lose.
            string why = WhyNot();
            if (why == null) { Trace("spacebar taken"); Arm(); return; }

            Trace("not panning -- " + why + " -- handing the space back");
            Decline();
        }

        /// <summary>
        /// The COM questions. Only asked on a press, so they cost nothing while nobody
        /// is panning.
        /// </summary>
        private string WhyNot()
        {
            try
            {
                dynamic window = _application.ActiveWindow;
                if (window == null) return "there is no active window";

                // ppViewNormal and ppViewSlide are the two that show a slide big enough
                // to need panning. A sorter or a notes page has nothing to pan.
                int view = (int)window.ViewType;
                if (view != 1 && view != 9) return "the view is " + view;

                // ppSelectionText: the caret is in a shape, so a space is a space.
                if ((int)window.Selection.Type == 3) return "the caret is in text";

                string pane = EnsureSlidePane(window);
                if (pane != null) return pane;
            }
            catch (Exception ex)
            {
                // No document open, a dialog up, a slide show running. All ordinary, and
                // all meaning no -- logged as an error this filled the log with a stack
                // trace every time somebody pressed a key at the start screen.
                return "PowerPoint refused the question: " + ex.Message;
            }
            return null;
        }

        private const int PpViewSlidePane = 1;
        private const int PpSelectionSlides = 1;

        /// <summary>
        /// Makes the SLIDE pane the active one, because nothing here works without it.
        ///
        /// THE WHOLE VIEW ANSWERS TO ONE WINDOW, BUT SCROLLING ANSWERS TO THE ACTIVE
        /// PANE. Click a thumbnail to change slides and the thumbnail strip becomes
        /// the active pane -- and then `PointsToScreenPixelsX` and `ScrollIntoView`
        /// both raise COMException "Illegal value" rather than returning anything
        /// wrong. Nothing can be measured and nothing can be scrolled, so holding the
        /// spacebar did nothing at all until the owner clicked once on the slide. He
        /// reported exactly that, and clicking is precisely what this now does for him.
        ///
        /// IT IS NOT DONE WHEN SEVERAL SLIDES ARE SELECTED. Measured: activating the
        /// slide pane collapses a two-slide selection down to one. Somebody who has
        /// picked out a run of slides in the strip is doing slide work, not panning, so
        /// the key goes back to them and their selection survives.
        /// </summary>
        private static string EnsureSlidePane(dynamic window)
        {
            dynamic active = window.ActivePane;
            if (active != null && Convert.ToInt32(active.ViewType) == PpViewSlidePane) return null;

            if (SelectedSlides(window) > 1) return "several slides are selected";

            dynamic panes = window.Panes;
            int count = Convert.ToInt32(panes.Count);
            for (int i = 1; i <= count; i++)
            {
                dynamic pane = panes.Item(i);
                if (Convert.ToInt32(pane.ViewType) != PpViewSlidePane) continue;
                pane.Activate();
                Trace("activated the slide pane");
                return null;
            }
            return "there is no slide pane in this view";
        }

        /// <summary>
        /// How many slides are picked out in the thumbnail strip, or 0 when the
        /// selection is not slides at all. Anything unanswerable counts as 0, which
        /// lets the pane be activated -- the safe way round, since the guard exists
        /// only to protect a selection that demonstrably exists.
        /// </summary>
        private static int SelectedSlides(dynamic window)
        {
            try
            {
                if (Convert.ToInt32(window.Selection.Type) != PpSelectionSlides) return 0;
                return Convert.ToInt32(window.Selection.SlideRange.Count);
            }
            catch { return 0; }
        }

        /// <summary>
        /// Gives the space back to PowerPoint and stays out of the way until the key is
        /// released. The registration has to go first, or the replayed keystroke comes
        /// straight back to us as another hotkey.
        /// </summary>
        private void Decline()
        {
            _declined = true;
            Release();
            try
            {
                keybd_event(VkSpace, 0x39, 0, IntPtr.Zero);
                keybd_event(VkSpace, 0x39, KeyEventKeyUp, IntPtr.Zero);
            }
            catch (Exception ex) { Log.Error("handing the spacebar back", ex); }
        }

        private const uint KeyEventKeyUp = 0x0002;

        [DllImport("user32.dll")]
        private static extern void keybd_event(byte key, byte scan, uint flags, IntPtr extra);

        /// <summary>
        /// Whether the spacebar should currently belong to the pan. CHEAP WIN32 plus
        /// the view of PowerPoint that the timer keeps fresh -- no COM here, because
        /// this runs on every tick.
        /// </summary>
        private bool WantSpacebar()
        {
            if (_application == null || _registrationFailed) return false;

            // Ctrl+Space resets character formatting and Alt+Space opens the window
            // menu. A registered hotkey with no modifiers does not fire for those, but
            // releasing the key while a modifier is held keeps the combinations clean.
            if (Down(VkControl) || Down(VkMenu) || Down(VkShift) || Down(VkLWin) || Down(VkRWin))
                return false;

            // Turned down on this press, and the key has not come up yet.
            if (_declined) return false;

            if (!PowerPointIsInFront()) return false;

            // A SPACE TYPED INTO ONE OF OUR OWN BOXES IS A SPACE: the font size box, a
            // margin, a name being renamed in the Selection pane. Control.FromHandle
            // answers non-null only for a window this assembly made, so it identifies
            // our controls -- but asking only that was far too broad, and refused to
            // arm whenever focus sat ANYWHERE in a pane, a plain button included. Every
            // editable control here is a real TextBox, which makes this the exact test.
            if (Control.FromHandle(FocusedWindow()) is TextBoxBase) return false;

            // Measured at this zoom and found to fit: there is nothing to pan, so the
            // key is not ours. Before the first measurement it is claimed, and the press
            // sorts it out.
            if (_measured && !_canPan) return false;

            return _rawCanvas.Contains(Cursor.Position);
        }

        private static bool Down(int key)
        {
            return (GetAsyncKeyState(key) & 0x8000) != 0;
        }

        // ---------------- the timer ----------------

        /// <summary>
        /// Keeps the cheap view of PowerPoint fresh for the hook, and does the work the
        /// hook is not allowed to do: measuring the canvas, which costs COM and scrolls.
        /// </summary>
        private void Poll()
        {
            if (_armed)
            {
                // The hotkey stays claimed for the whole hold, so the auto-repeat that
                // used to fill shapes with spaces is swallowed with it. Release is
                // noticed here rather than by a second hotkey: MOD_NOREPEAT means one
                // message per press, and there is no key-up message at all.
                if (!PowerPointIsInFront() || !Down(VkSpace)) { Disarm(); return; }
                return;
            }

            // A declined press stands down only once the key is physically up.
            if (_declined && !Down(VkSpace)) _declined = false;

            TrackCanvas();

            bool want = WantSpacebar();
            if (!want) { if (_registered) Release(); return; }
            if (_registered) return;

            Claim();
            if (!_registered || !Down(VkSpace)) return;

            // THE KEY WENT DOWN BEFORE WE OWNED IT, and RegisterHotKey only fires on a
            // FRESH press -- so this one would be lost entirely. That is the owner's
            // "sometimes the cursor is an arrow and the pan does not work": holding
            // space and THEN moving onto the slide, which is how every drawing program
            // behaves, could never arm, because by the time the pointer arrived and the
            // claim was granted the press was long over.
            if (WhyNot() == null) { Trace("space was already down on arrival"); Arm(); return; }

            // Not ours after all. Stand down rather than replay: PowerPoint already
            // received this press the moment it happened, and holding the claim would
            // swallow the auto-repeat of somebody typing.
            _declined = true;
            Release();
        }

        /// <summary>
        /// Follows the slide-area window. Pure Win32 and cheap enough to run every tick,
        /// which is the point -- nothing here can go stale between a press and the claim.
        /// </summary>
        private void TrackCanvas()
        {
            if (_application == null || !PowerPointIsInFront()) return;

            Rectangle raw;
            if (!FindCanvas(out raw)) return;
            if (raw == _rawCanvas) return;

            // The window moved or resized, so the measurement is stale.
            _rawCanvas = raw;
            _measured = false;
        }

        private void RefineCanvas()
        {
            try
            {
                Measure(_application.ActiveWindow);
                if (!_measured) return;
                if (!_canPan) { if (_armed) Disarm(); return; }
                if (_armed && _overlay != null) _overlay.Bounds = _rawCanvas;
            }
            catch (Exception ex) { Log.Error("measuring the slide canvas", ex); }
        }

        [DllImport("user32.dll")]
        private static extern bool GetGUIThreadInfo(uint thread, ref GuiThreadInfo info);

        [StructLayout(LayoutKind.Sequential)]
        private struct GuiThreadInfo
        {
            public int Size;
            public int Flags;
            public IntPtr Active, Focus, Capture, MenuOwner, MoveSize, Caret;
            public Rect CaretRect;
        }

        /// <summary>
        /// The window with the keyboard focus. GetFocus only answers for the CALLING
        /// thread, which is never the one being typed into; GetGUIThreadInfo with a
        /// thread of zero asks about the foreground one.
        /// </summary>
        private static IntPtr FocusedWindow()
        {
            var info = new GuiThreadInfo();
            info.Size = Marshal.SizeOf(typeof(GuiThreadInfo));
            return GetGUIThreadInfo(0, ref info) ? info.Focus : IntPtr.Zero;
        }

        private void Arm()
        {
            // MEASURED HERE, BEFORE THE OVERLAY IS EVEN SHOWN. Leaving it to the timer
            // meant the three calibration scrolls landed in the middle of a drag that
            // had already started, and the drag origin captured before them no longer
            // described the view: a 140x90 drag came out as 1x144. The key press is the
            // quiet moment -- nothing is moving yet, and COM is fine on this thread.
            //
            // ASKED EVERY TIME, not only when nothing has been measured yet. Measure()
            // owns the decision and returns after four cheap reads when the slide, the
            // zoom and the window are all unchanged. Guarding the CALL with _measured
            // meant the zoom and slide checks inside it could never run at all, so the
            // first measurement of a session was the only one that ever happened.
            RefineCanvas();

            // NOT ARMED WITHOUT A MEASUREMENT. This used to fall through and show the
            // overlay anyway, on the reasoning that the timer would measure a moment
            // later -- it no longer does, so the overlay appeared, the cursor changed
            // to the pan cursor, and dragging did nothing whatever. Promising a pan
            // that cannot happen is worse than not arming.
            //
            // The spacebar is NOT handed back here. It has already been swallowed, and
            // replaying it with a shape selected is what types a space into the shape,
            // which is the bug this whole class exists to prevent. One lost space beats
            // that every time.
            if (!_measured) { Trace("could not measure the canvas -- not arming"); return; }
            if (!_canPan) { Trace("nothing to pan at this zoom"); return; }

            if (_overlay == null)
            {
                _overlay = new PanOverlay();
                _overlay.Started += OnDragStarted;
                _overlay.Dragged += OnDragged;
                _overlay.Finished += OnDragFinished;
            }

            // THE WINDOW, NOT THE MEASUREMENT. The overlay only has to put the pan
            // cursor and the drag capture over the editing area, and the slide-area
            // window already is that to within a ruler and a scrollbar. The measured
            // rectangle is in ScrollIntoView's coordinates, not the screen's, and
            // every attempt to use it here has put the overlay somewhere else.
            //
            // It therefore also covers the thumbnail strip, the rulers and the notes
            // pane. That is deliberate: it lasts only while the spacebar is physically
            // held, and dragging there pans rather than doing nothing -- a far smaller
            // surprise than a slide area where the cursor works in one corner.
            _overlay.Bounds = _rawCanvas;
            _overlay.Show();
            _armed = true;
            Trace("armed over " + _overlay.Bounds);
        }

        private void Disarm()
        {
            _armed = false;
            Release();
            if (_overlay == null) return;
            try { _overlay.Stop(); _overlay.Hide(); }
            catch (Exception ex) { Log.Error("hiding the pan overlay", ex); }
        }

        // ---------------- the drag ----------------

        private void OnDragStarted()
        {
            try
            {
                dynamic window = _application.ActiveWindow;
                ReadTransform(window);
                _startOriginX = Pixels(delegate { return window.PointsToScreenPixelsX(0); });
                _startOriginY = Pixels(delegate { return window.PointsToScreenPixelsY(0); });
                _tracing = Chatty;
                Trace(string.Format("drag starts: origin {0},{1} scale {2},{3}",
                                    _startOriginX, _startOriginY, _scaleX, _scaleY));
            }
            catch (Exception ex) { Log.Error("reading the view transform", ex); }
        }

        /// <summary>
        /// Learns the rectangle a scroll must be asked in, and decides whether there is
        /// anything to pan at all.
        ///
        /// SIZE IS THE PART THAT MATTERS, and getting it wrong is what broke panning.
        /// ScrollIntoView moves only when the rectangle it is handed is NOT ALREADY
        /// FULLY VISIBLE, so a rectangle the size of the viewport that is asked for a
        /// pixel to the left pokes out by exactly a pixel and scrolls by exactly a
        /// pixel. A rectangle SMALLER than the viewport by k can be shifted by up to k
        /// and still sit entirely inside it, so nothing happens: a dead zone k wide.
        /// A rectangle LARGER than the viewport pokes out on both sides at once,
        /// which PowerPoint mostly answers by doing nothing at all.
        ///
        /// That dead zone is the owner's "I can only pan backwards, not back down".
        /// The previous build clamped a negative inset to zero and then intersected
        /// the result with the window, which cut a 1450x877 rectangle down to
        /// 1450x322 -- a 566 pixel dead zone, all of it on one side, so one direction
        /// worked perfectly and the other did nothing.
        ///
        /// The measurement itself is direct. ScrollIntoView stops the moment a point
        /// is visible, so asking for the far corner and then the origin leaves slide
        /// (0,0) at one end of the travel and the far corner at the other, and the
        /// distance between them is the viewport. Far corner FIRST, because the near
        /// one may already be in view and a scroll that does not happen teaches
        /// nothing.
        ///
        /// AN AXIS THAT DOES NOT OVERFLOW CANNOT BE MEASURED THIS WAY, and there the
        /// slide's own on-screen span is exactly right: the slide fits, so its span is
        /// no bigger than the viewport, so the rectangle can never cause the no-op
        /// above -- and the axis cannot scroll anyway, so its size never has to force
        /// anything. (That same span was once used for the OVERLAY, where it was
        /// badly wrong, because it moves with the scroll. Different rectangle.)
        /// </summary>
        private void Measure(dynamic window)
        {
            ReadTransform(window);
            int slide = SlideIndex(window);
            if (_measured
                && slide == _measuredSlide
                && Math.Abs(_scaleX - _measuredAtScaleX) < 0.001
                && Math.Abs(_scaleY - _measuredAtScaleY) < 0.001) return;

            double slideW = Convert.ToDouble(window.Presentation.PageSetup.SlideWidth);
            double slideH = Convert.ToDouble(window.Presentation.PageSetup.SlideHeight);
            if (slideW <= 0 || slideH <= 0) return;

            double ox = Pixels(delegate { return window.PointsToScreenPixelsX(0); });
            double oy = Pixels(delegate { return window.PointsToScreenPixelsY(0); });

            // THE VIEW IS DRIVEN TO THE OPPOSITE EXTREME BEFORE EACH CORNER IS ASKED
            // FOR, and that is what finally made this measurement repeatable.
            //
            // ScrollIntoView lands a point on whichever edge it ARRIVES OVER: a point
            // below the viewport is brought up to the bottom edge, one above it down to
            // the top edge. So the slide's origin only lands flush on the TOP-LEFT if
            // the view is somewhere below and right of it when you ask -- and the far
            // corner only lands flush on the BOTTOM-RIGHT if the view is above and left.
            // Ask from the wrong side, or from a position where the corner is already
            // visible and nothing moves at all, and the reading is simply wherever the
            // view happened to be.
            //
            // Settling alone did not fix it, because settling repeats only while the
            // view MOVES and a visible corner never moves once. Measured across the
            // owner's seven slides, the SAME slide gave heights of 879, 664, 539 and
            // 425 depending only on where the view was beforehand -- and every
            // shortfall is a dead zone that pans one way and refuses to come back. The
            // four-phase walk gives 1467x879 on all seven, at two zooms, with asks of
            // 8, 60 and 250 pixels landing exactly in both directions.
            //
            // A point far outside the slide is the forcing move: it can never already
            // be visible, so it always drives the view as far as the scroll range goes.
            ScrollToCorner(window, -Far, -Far);
            ScrollToCorner(window, (float)slideW, (float)slideH);
            double bx = Pixels(delegate { return window.PointsToScreenPixelsX(0); });
            double by = Pixels(delegate { return window.PointsToScreenPixelsY(0); });

            ScrollToCorner(window, (float)slideW + Far, (float)slideH + Far);
            ScrollToCorner(window, 0f, 0f);
            double ax = Pixels(delegate { return window.PointsToScreenPixelsX(0); });
            double ay = Pixels(delegate { return window.PointsToScreenPixelsY(0); });

            // A scroll that happened means that axis overflows, which is the same thing
            // as there being something to pan on it.
            bool overflowX = Math.Abs(ax - bx) >= 1;
            bool overflowY = Math.Abs(ay - by) >= 1;

            // NOT CLAMPED AND NOT INTERSECTED WITH THE WINDOW. This is where the view
            // scrolls, not where the canvas is drawn, and on a deck with content parked
            // off the slide the two are hundreds of pixels apart. Forcing it inside the
            // window is what produced the dead zone above.
            double left = overflowX ? ax : ox;
            double top = overflowY ? ay : oy;
            double right = (overflowX ? bx : ox) + slideW * _scaleX;
            double bottom = (overflowY ? by : oy) + slideH * _scaleY;

            // A BOUND, NOT A CORRECTION. The viewport is part of the slide-area window,
            // so it cannot be bigger than it -- and a rectangle bigger than the viewport
            // pokes out on both sides at once, which PowerPoint answers by doing nothing
            // whatever. Measured it never fires: 1467x879 against a 1776x968 window. It
            // is here so that a reading that goes wrong in the one direction that kills
            // the feature outright degrades into a dead zone instead.
            int wide = Math.Min((int)Math.Round(right - left), _rawCanvas.Width);
            int tall = Math.Min((int)Math.Round(bottom - top), _rawCanvas.Height);

            _pan = new Rectangle((int)Math.Round(left), (int)Math.Round(top), wide, tall);

            // BACK EXACTLY WHERE IT WAS, and exactly matters. One asking scroll leaves
            // the view a pixel or two out, which the owner sees as the slide "shifting
            // slightly" the first time a pan is started at a new zoom. The same
            // measure-and-correct loop the pan itself uses closes that out, and it can
            // run only now that _pan is set.
            if (overflowX || overflowY) SeekOrigin(window, ox, oy);

            _canPan = overflowX || overflowY;
            _measured = true;
            _measuredSlide = slide;
            _measuredAtScaleX = _scaleX;
            _measuredAtScaleY = _scaleY;

            Log.Write(string.Format(
                "PowerPan measured on slide {0} at scale {1}: scroll rect {2} ({3}x{4},"
                + " overflow {5}{6}), slide window {7}",
                slide, Math.Round(_scaleX, 3), _pan.Location, _pan.Width, _pan.Height,
                overflowX ? "x" : "-", overflowY ? "y" : "-", _rawCanvas));
        }

        /// <summary>
        /// Scrolls at a point until the view stops moving. Two calls is the normal
        /// cost: one that moves and one that confirms it cannot move again.
        ///
        /// NOTE WHAT THIS DOES NOT DO. Settling cannot tell "already at the limit" from
        /// "already visible, so nothing moved" -- both look like a call that did not
        /// move. Reaching a real extreme needs a point that cannot be visible, which is
        /// what Far is for; see Measure.
        /// </summary>
        private static void ScrollToCorner(dynamic window, float x, float y)
        {
            double wasX = Pixels(delegate { return window.PointsToScreenPixelsX(0); });
            double wasY = Pixels(delegate { return window.PointsToScreenPixelsY(0); });
            for (int attempt = 0; attempt < 5; attempt++)
            {
                window.ScrollIntoView(x, y, 0f, 0f, 0);
                double nowX = Pixels(delegate { return window.PointsToScreenPixelsX(0); });
                double nowY = Pixels(delegate { return window.PointsToScreenPixelsY(0); });
                if (nowX == wasX && nowY == wasY) return;
                wasX = nowX;
                wasY = nowY;
            }
        }

        /// <summary>
        /// Which slide is on screen, or -1 when PowerPoint will not say -- a master
        /// view, a slide show, nothing open. -1 never equals a real index, so an
        /// unanswerable view simply re-measures, which is the safe way round.
        /// </summary>
        private static int SlideIndex(dynamic window)
        {
            try { return Convert.ToInt32(window.View.Slide.SlideIndex); }
            catch { return -1; }
        }

        /// <summary>Reads the view transform: where slide zero is, and how big a point is.</summary>
        private void ReadTransform(dynamic window)
        {
            double x0 = Pixels(delegate { return window.PointsToScreenPixelsX(0); });
            double y0 = Pixels(delegate { return window.PointsToScreenPixelsY(0); });
            _scaleX = (Pixels(delegate { return window.PointsToScreenPixelsX(100); }) - x0) / 100.0;
            _scaleY = (Pixels(delegate { return window.PointsToScreenPixelsY(100); }) - y0) / 100.0;
            if (Math.Abs(_scaleX) < 0.001) _scaleX = 1;
            if (Math.Abs(_scaleY) < 0.001) _scaleY = 1;
        }

        /// <summary>
        /// Scrolls until slide point zero sits at the wanted screen pixel, measuring
        /// what it got after each attempt. Shared by the pan and by the restore at the
        /// end of a measurement, because they are the same problem.
        /// </summary>
        private bool SeekOrigin(dynamic window, double wantedX, double wantedY)
        {
            double askLeft = 0, askTop = 0;
            bool asked = false;

            for (int pass = 0; pass < MaxPasses; pass++)
            {
                double originX = Pixels(delegate { return window.PointsToScreenPixelsX(0); });
                double originY = Pixels(delegate { return window.PointsToScreenPixelsY(0); });

                double shortX = wantedX - originX;
                double shortY = wantedY - originY;
                if (Math.Abs(shortX) < 1 && Math.Abs(shortY) < 1) return true;

                double width = _pan.Width / _scaleX;
                double height = _pan.Height / _scaleY;

                // EVERY PASS AFTER THE FIRST CORRECTS THE LAST ASK, it does not build a
                // fresh one out of _pan. That distinction is the difference between a
                // loop that converges and one that cannot.
                //
                // Recomputing from _pan puts the SAME error back in on every pass: if
                // the rectangle's edge is off by e, the view lands e short, the next
                // pass asks for e more from the same wrong edge and lands e short
                // again. Three passes, no progress, and the drag ends up a fixed
                // distance from the pointer -- which is seen as the slide jumping once
                // when the drag starts and then tracking perfectly.
                //
                // Shifting the PREVIOUS ask by what is still missing cancels e
                // whatever it was, because the ask and the landing move together. The
                // rectangle therefore only has to be the right SIZE; its position is a
                // first guess that pays for itself by making pass one enough.
                if (!asked)
                {
                    askLeft = (_pan.Left - originX) / _scaleX - shortX / _scaleX;
                    askTop = (_pan.Top - originY) / _scaleY - shortY / _scaleY;
                    asked = true;
                }
                else
                {
                    askLeft -= shortX / _scaleX;
                    askTop -= shortY / _scaleY;
                }

                window.ScrollIntoView((float)askLeft, (float)askTop, (float)width, (float)height, 0);

                double landedX = Pixels(delegate { return window.PointsToScreenPixelsX(0); });
                double landedY = Pixels(delegate { return window.PointsToScreenPixelsY(0); });

                if (_tracing)
                {
                    _tracing = false;
                    Trace(string.Format(
                        "pass {0}: short {1},{2} -> asked for {3},{4} size {5}x{6}"
                        + " -- origin {7},{8} became {9},{10}",
                        pass, Math.Round(shortX, 1), Math.Round(shortY, 1),
                        Math.Round(askLeft, 1), Math.Round(askTop, 1),
                        Math.Round(width, 1), Math.Round(height, 1),
                        originX, originY, landedX, landedY));
                }

                // THE RECTANGLE IS NOT UPDATED FROM HERE, and that is the fix for a
                // real bug. This used to infer its edge as landed + asked-for, which
                // holds only when the requested rectangle arrived flush against the
                // viewport edge. A scroll that CLAMPS at the edge of the slide moves
                // less than it was asked for, so the inference is wrong -- and it then
                // overwrote a measurement that was exactly right, silently, with no way
                // to tell a drifting canvas from a correct one.
                bool movedX = Math.Abs(landedX - originX) >= 0.5;
                bool movedY = Math.Abs(landedY - originY) >= 0.5;

                // Neither axis moved: the slide is against that edge already. There is
                // nothing further to ask for.
                if (!movedX && !movedY) return false;
            }
            return false;
        }

        private void OnDragged(Point moved)
        {
            int now = Environment.TickCount;
            if (unchecked(now - _lastPan) < PanEveryMs) return;
            _lastPan = now;

            try { PanTo(_startOriginX + moved.X, _startOriginY + moved.Y); }
            catch (Exception ex) { Log.Error("panning the slide", ex); }
        }

        private void OnDragFinished(Point moved)
        {
            // Not throttled: this is the one that has to land where the pointer is.
            try { PanTo(_startOriginX + moved.X, _startOriginY + moved.Y); }
            catch (Exception ex) { Log.Error("finishing the pan", ex); }
        }

        private void PanTo(double wantedOriginX, double wantedOriginY)
        {
            // Without a measured canvas the viewport size is unknown, and asking with
            // the window rectangle is what produced a 339 pixel jump on the first step.
            if (!_measured || !_canPan) return;
            SeekOrigin(_application.ActiveWindow, wantedOriginX, wantedOriginY);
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

        // ---------------- finding the canvas ----------------

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int key);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr parent, EnumWindowsProc callback, IntPtr data);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder name, int length);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr window, out Rect rect);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr window);

        private delegate bool EnumWindowsProc(IntPtr window, IntPtr data);

        [StructLayout(LayoutKind.Sequential)]
        private struct Rect { public int Left, Top, Right, Bottom; }

        private static readonly int OurProcessId = System.Diagnostics.Process.GetCurrentProcess().Id;

        /// <summary>
        /// True when the window with the keyboard belongs to this process -- which is
        /// PowerPoint, since this code runs inside it. Cheaper and more reliable than
        /// comparing window handles, which change as documents open and close.
        /// </summary>
        private static bool PowerPointIsInFront()
        {
            IntPtr front = GetForegroundWindow();
            if (front == IntPtr.Zero) return false;
            uint owner;
            GetWindowThreadProcessId(front, out owner);
            return owner == (uint)OurProcessId;
        }

        /// <summary>
        /// The slide area, as the largest visible mdiClass window under the frame. Only
        /// a starting guess: it is the MDI child frame, so it includes the thumbnail
        /// strip and the rulers, none of which has a window of its own. Measure()
        /// replaces it with the truth.
        /// </summary>
        private static bool FindCanvas(out Rectangle canvas)
        {
            canvas = Rectangle.Empty;
            IntPtr frame = GetForegroundWindow();
            if (frame == IntPtr.Zero) return false;

            Rectangle best = Rectangle.Empty;
            EnumChildWindows(frame, delegate (IntPtr child, IntPtr data)
            {
                var name = new StringBuilder(64);
                GetClassName(child, name, name.Capacity);
                if (name.ToString() != "mdiClass" || !IsWindowVisible(child)) return true;
                Rect r;
                if (!GetWindowRect(child, out r)) return true;
                var found = Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
                if (found.Width * (long)found.Height > best.Width * (long)best.Height) best = found;
                return true;
            }, IntPtr.Zero);

            if (best.Width < 80 || best.Height < 80) return false;
            canvas = best;
            return true;
        }
    }
}
