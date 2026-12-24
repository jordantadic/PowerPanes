using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PowerPanes.AddIn.Interop;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Creates and keeps track of the task panes.
    ///
    /// A custom task pane belongs to ONE document window, not to the application: open a
    /// second presentation and it has no pane until one is made for it. That is why this
    /// keeps a pane per window and makes a new one when an unseen window is activated,
    /// rather than creating a single pane at startup and assuming it follows the user.
    ///
    /// There are now two KINDS of pane, and each window gets one of each. They are kept in
    /// one list rather than one list apiece, because every operation here -- pruning dead
    /// windows, suspending during a slide show, releasing on shutdown -- applies to all of
    /// them equally, and splitting that would mean writing it twice.
    /// </summary>
    internal class PaneHost : IDisposable
    {
        private const int RetryAttempts = 20;

        /// <summary>One kind of pane: what to ask Office for, and how to reach what it made.</summary>
        private class Kind
        {
            internal string ProgId;
            internal string Title;
            internal int Width;

            /// <summary>
            /// A width in logical pixels this pane may not be dragged under, or 0 for no
            /// floor. See <see cref="PaneHost.HoldWidth"/>.
            /// </summary>
            internal int MinWidth;
            internal Func<IHostedPane> Fallback;
            internal Action<IHostedPane, bool> Polling;
            internal bool Wanted = true;
        }

        private readonly Kind[] _kinds =
        {
            // ORDER MATTERS, and it is the opposite of what it looks like: Office docks
            // each new right-hand pane CLOSER TO THE SLIDE than the ones already there, so
            // the one created FIRST ends up furthest right. Selection is asked for first so
            // that Format sits beside the slide, where its drawing is, and Selection sits
            // outside it.
            // PowerMove is asked for FIRST so it docks furthest right, outside the two
            // panes the owner already has in place -- adding a pane must not move the ones
            // that were there.
            //
            // WHICH PANES START OPEN IS NOW THE OWNER'S, read from the registry rather
            // than written here (ribbon checkboxes, 2026-11-30). The DEFAULTS are the
            // behavior this file used to hard-code: PowerProperties and PowerLayers on,
            // PowerMove off, because three panes at once cost about 860 pixels and
            // PowerMove is reached for a few times a deck rather than constantly. Wanted
            // is also the live "should this be on screen" flag that SetVisible writes, and
            // that is fine: the stored preference is only ever read here, at construction,
            // so closing a pane for the afternoon cannot rewrite tomorrow morning.
            // PowerPlay is asked for FIRST so it docks furthest right of all, outside the
            // three panes that were already there. Off by default: it is a fourth pane and
            // the owner should choose to have it, not find it.
            new Kind
            {
                ProgId = PlayPane.ProgIdName, Title = "PowerPlay", Width = 330,
                Wanted = Settings.Read(Settings.StartupPlay, false),
                Fallback = delegate { return PlayPane.Latest; },
                Polling = delegate (IHostedPane pane, bool on)
                {
                    var play = pane as PlayPane;
                    if (play != null) play.SetPolling(on);
                }
            },
            new Kind
            {
                ProgId = MovePane.ProgIdName, Title = "PowerMove", Width = 300,
                Wanted = Settings.Read(Settings.StartupMove, false),
                Fallback = delegate { return MovePane.Latest; },
                Polling = delegate (IHostedPane pane, bool on)
                {
                    var move = pane as MovePane;
                    if (move != null) move.SetPolling(on);
                }
            },
            new Kind
            {
                ProgId = SelectionPane.ProgIdName, Title = "PowerLayers", Width = 260,
                Wanted = Settings.Read(Settings.StartupLayers, true),
                Fallback = delegate { return SelectionPane.Latest; },
                Polling = delegate (IHostedPane pane, bool on)
                {
                    var selection = pane as SelectionPane;
                    if (selection != null) selection.SetPolling(on);
                }
            },
            new Kind
            {
                ProgId = FormatPane.ProgIdName, Title = "PowerProperties", Width = 300,

                // THE OWNER MEASURED THIS ONE, 2026-12-04: "285 pixels is the ideal width
                // of the Properties Pane ... is there a way to prevent the PowerProperties
                // Pane from being minimized in width any smaller than 285px?" It is the
                // only pane with a floor, because it is the only one he has asked for. The
                // number lives on the pane, which is the thing that has to notice.
                MinWidth = FormatPane.FloorWidth,
                Wanted = Settings.Read(Settings.StartupProperties, true),
                Fallback = delegate { return FormatPane.Latest; },
                Polling = delegate (IHostedPane pane, bool on)
                {
                    var format = pane as FormatPane;
                    if (format != null) format.SetPolling(on);
                }
            }
        };

        private readonly dynamic _application;
        private dynamic _factory;
        private readonly List<Entry> _panes = new List<Entry>();
        private readonly Timer _retry;
        private readonly Timer _settle;
        private readonly Timer _observe;

        /// <summary>The theme the panes were last drawn for, and whether it was being changed.</summary>
        private bool _dark = OfficeTheme.IsDark();
        private bool _changingTheme;
        private int _retriesLeft;
        private bool _gaveUp;

        /// <summary>True from a show's beginning to its end, when we have hidden the panes.</summary>
        private bool _suspended;
        private int _quiet;

        private class Entry
        {
            internal dynamic Ctp;
            internal object Window;           // the DocumentWindow this pane belongs to
            internal IntPtr WindowId;         // ...and its COM identity, which outlives the RCW
            internal IHostedPane Control;
            internal Kind Kind;

            /// <summary>
            /// Whether this pane was on screen the last time anybody looked OUTSIDE a slide
            /// show. It is what a show's end puts back. See <see cref="Observe"/>.
            /// </summary>
            internal bool Shown;

            /// <summary>Looks in a row that disagreed with <see cref="Shown"/>.</summary>
            internal int Differs;
        }

        /// <summary>
        /// A COM object's identity is its IUnknown pointer, NOT the reference of the RCW
        /// wrapping it. Two wrappers for one window share an IUnknown; two genuinely
        /// different windows never do. Measured 2026-11-27 against a live PowerPoint:
        /// consecutive ActiveWindow calls and a windowed-slide-show round trip all agreed.
        ///
        /// The pointer is released immediately and kept only as a VALUE to compare. That is
        /// safe because every object we compare is one we are already holding a reference
        /// to, so it cannot be freed and its address cannot be reused underneath us.
        /// </summary>
        private static IntPtr Identity(object comObject)
        {
            if (comObject == null) return IntPtr.Zero;
            try
            {
                IntPtr unknown = Marshal.GetIUnknownForObject(comObject);
                Marshal.Release(unknown);
                return unknown;
            }
            catch { return IntPtr.Zero; }
        }

        internal PaneHost(dynamic application)
        {
            _application = application;

            // PowerPoint hands over the pane factory before it has a usable document window:
            // measured on 2026-11-26, the first attempt failed with PowerPoint throwing from
            // DocumentWindow.HWND. Rather than guess how long it needs, keep asking until it
            // works, then stop -- that is also what covers opening a file from Explorer,
            // where the window arrives well after the add-in loads.
            _retry = new Timer { Interval = 1000 };
            _retry.Tick += delegate
            {
                if (--_retriesLeft <= 0) { _retry.Stop(); _gaveUp = true; }
                EnsureForActiveWindow();
            };

            // SEPARATE FROM THE RETRY ON PURPOSE. This one waits for a mouse button to
            // come up, which is a few hundred milliseconds, and it must not spend the
            // twenty attempts the retry budget holds for a window that is not ready --
            // somebody holding the button down for ten seconds would otherwise burn the
            // lot and give up for good.
            _settle = new Timer { Interval = 120 };
            _settle.Tick += delegate { _settle.Stop(); EnsureForActiveWindow(); };

            _observe = new Timer { Interval = 500 };
            _observe.Tick += delegate { Observe(); };
            _observe.Start();
        }

        /// <summary>True when at least one pane is meant to be on screen.</summary>
        internal bool Wanted
        {
            get
            {
                foreach (Kind kind in _kinds) if (kind.Wanted) return true;
                return false;
            }
        }

        internal void FactoryAvailable(object factory)
        {
            _factory = factory;
            Log.Write("task pane factory received");
            EnsureForActiveWindow();
        }

        /// <summary>
        /// Makes sure the window in front has the panes it should. Safe to call as often as
        /// you like: it does nothing for a pane that already exists, and nothing when
        /// PowerPoint has no usable document window, which is the case on the start screen.
        /// </summary>
        /// <summary>
        /// Raised whenever the set of panes on screen may have changed.
        ///
        /// THE RIBBON NEEDS THIS AND HAD NO WAY TO KNOW. Its toggles ask `getPressed`,
        /// which runs when the ribbon LOADS -- and the panes are created several seconds
        /// later, by the retry and settle timers below, long after the ribbon has made up
        /// its mind. So every button came up unpressed and nothing ever told it otherwise.
        /// The owner noticed it on the Home tab copies and found the workaround himself:
        /// pressing a button for a pane that is already open corrects BOTH copies, because
        /// pressing one is the only thing that ever invalidated anything.
        /// </summary>
        internal Action PanesChanged;

        /// <summary>
        /// Raised when a show we hid the panes for is plainly over and nothing said so.
        /// See <see cref="Observe"/>.
        /// </summary>
        internal Action ShowIsOver;

        /// <summary>
        /// Notices a pane being closed from its own X.
        ///
        /// NOTHING TELLS US. The X belongs to the frame Office draws, and closing a pane
        /// with it calls no code here, so Kind.Wanted went on saying "yes" about a pane the
        /// owner had put away. Nothing looked wrong until a slide show ended: the restore
        /// went by Wanted and brought every such pane back (owner, 2026-12-24: "Every time a
        /// show ends (Reading View or Slide Show), all 4 panes are displayed regardless of
        /// the previous state"). A reading view also rebuilds the document window, and the
        /// panes for the new window are chosen by Wanted too, so the flag itself has to be
        /// right -- remembering which panes were visible would fix only half of it.
        ///
        /// ONLY CHANGES COUNT, AND ONLY OUTSIDE A SHOW. During one the panes are hidden
        /// because we hid them, and reading that back would record it as the owner's wish.
        ///
        /// AND ONLY IN A WINDOW THAT STILL EXISTS, TWICE RUNNING. A reading view destroys the
        /// document window, and for about a second its orphaned panes go on answering
        /// questions. Believing "not visible" from one of those would record all four as
        /// closed and bring back none, which is this same bug the other way round.
        /// </summary>
        private void Observe()
        {
            try
            {
                bool? presenting = ShowOnScreen();

                if (_suspended)
                {
                    // THE END OF A SHOW IS AN EVENT, AND EVENTS GET LOST. Two seconds with
                    // PowerPoint answering that no show is up is as good as being told.
                    _quiet = presenting == false ? _quiet + 1 : 0;
                    if (_quiet < 4) return;
                    _quiet = 0;
                    Log.Write("the show is over but no event said so; ending it here");
                    var over = ShowIsOver;
                    if (over != null) over(); else Suspend(false);
                    return;
                }

                if (presenting != false) return;
                FollowTheme();
                List<IntPtr> live = null;
                foreach (Entry entry in _panes)
                {
                    bool now;
                    try { now = (bool)entry.Ctp.Visible; }
                    catch { continue; }                     // its window is gone
                    if (now == entry.Shown) { entry.Differs = 0; continue; }

                    if (live == null) live = LiveWindows();
                    if (live == null) return;               // no answer, so no conclusion
                    if (!live.Contains(entry.WindowId) || ++entry.Differs < 2) continue;

                    entry.Differs = 0;
                    entry.Shown = now;
                    entry.Kind.Wanted = now;
                    Log.Write(entry.Kind.Title + (now ? " was opened" : " was closed")
                              + " from its own frame; remembered");
                }
            }
            catch (Exception ex) { Log.Error("PaneHost.Observe", ex); }
        }

        /// <summary>
        /// Redraws the panes when Office's theme changes, whether from the Dark mode button,
        /// from the Options window, or because Windows switched and Office follows it. The
        /// ribbon is asked again even when nothing changed, because a press Office did not act
        /// on has left the button showing the wrong thing.
        /// </summary>
        private void FollowTheme()
        {
            if (OfficeTheme.Busy) { _changingTheme = true; return; }
            bool dark = OfficeTheme.IsDark();
            if (dark != _dark)
            {
                if (Mouse.ButtonDown) return;
                _dark = dark;
                _changingTheme = false;
                Rebuild("Office is now " + (dark ? "dark" : "light"));
                Changed();
            }
            else if (_changingTheme) { _changingTheme = false; Changed(); }
        }

        /// <summary>Whether a show is up, or null when PowerPoint will not say.</summary>
        private bool? ShowOnScreen()
        {
            try { return (int)_application.SlideShowWindows.Count > 0; }
            catch { return null; }
        }

        private void Changed()
        {
            try { var handler = PanesChanged; if (handler != null) handler(); }
            catch (Exception ex) { Log.Error("PaneHost.PanesChanged", ex); }
        }

        internal void EnsureForActiveWindow()
        {
            if (_factory == null || !Wanted) return;
            if (Presenting()) { ScheduleRetry(); return; }

            // NOT WHILE A MOUSE BUTTON IS DOWN. Docking a pane, removing an orphaned one
            // or setting a width all resize PowerPoint's document window, and a resize
            // mid-click costs PowerPoint the mouse capture it is holding for a shape
            // drag: it never sees the button come up, so the shape follows the cursor
            // afterwards with nothing held. That is the bug the owner reported on
            // 2026-11-30, and the log is what made this the first suspect -- the panes
            // are docked about four seconds into every cold start, which is exactly
            // where the first click of a session lands. Waiting is free: a pane that
            // appears 120ms later is a pane nobody noticed waiting for.
            if (Mouse.Busy("docking a pane"))
            {
                _settle.Start();
                return;
            }

            object window;
            try { window = _application.ActiveWindow; }
            catch { ScheduleRetry(); return; }       // start screen, or still opening
            if (window == null) { ScheduleRetry(); return; }

            Prune();

            bool failed = false;
            foreach (Kind kind in _kinds)
            {
                if (!kind.Wanted || Find(window, kind) != null) continue;
                try { Create(window, kind); }
                catch (Exception ex)
                {
                    // THE HRESULT IS THE ONLY USEFUL PART OF THIS. Office answers every
                    // such failure with "Unable to create specified ActiveX control",
                    // naming neither the control nor the reason. 0x80040154 is
                    // class-not-registered, 0x80004005 is the control itself refusing --
                    // and that is the difference between fixing the installer and fixing
                    // the pane. Without it this cost two build-and-install cycles of
                    // guessing.
                    Log.Write("creating the " + kind.Title + " pane failed, HRESULT 0x"
                              + ex.HResult.ToString("X8") + " (" + ex.GetType().Name
                              + "): " + ex.Message);
                    failed = true;
                }
            }

            Changed();

            if (failed) ScheduleRetry(); else _retry.Stop();
        }

        /// <summary>
        /// The pane of this kind already on this window, or null.
        ///
        /// THIS USED TO ASK ReferenceEquals, AND THAT IS WHAT DUPLICATED THE PANES. Toggling
        /// Reading View and back left the owner with three PowerProperties and three
        /// PowerLayers docked side by side, one pair per toggle. The add-in log is where it
        /// showed: `pane created (5 open)`, `(7 open)` with nothing pruned in between, so a
        /// window that demonstrably already had its panes did not match. Reference identity
        /// holds only while the CLR hands back the same wrapper, which is not something
        /// PowerPoint promises across a view change.
        ///
        /// HWND would be the obvious answer and is not available: `DocumentWindow.HWND`
        /// answers DISP_E_MEMBERNOTFOUND on this build. IUnknown is both available and the
        /// actual definition of COM identity.
        /// </summary>
        /// <summary>
        /// HOW WIDE A PANE OPENS, and why it is no longer one number (owner's report,
        /// 2026-11-30: "some clipping of the enlarged icons ... it might make sense to
        /// enact a unique minimum width for each scale so nothing gets cropped").
        ///
        /// TWO ANSWERS, AND THE WIDER ONE WINS.
        ///
        /// The first is Kind.Width put through the theme. Everything drawn in these panes
        /// scales by one factor -- cells, padding, the label column, the font -- so a width
        /// that fitted at 100% fits at 150% multiplied by 1.5. That is the whole argument,
        /// and it needs no table of per-scale numbers to keep current.
        ///
        /// The second is what the rows actually ask for, from LabeledSection.PreferredWidth.
        /// It exists because the first answer assumes the 100% width was comfortable, and
        /// at least one row was already within a few pixels of its pane before any of this
        /// -- so scaling a width that was marginal gives a width that is still marginal.
        /// Measuring catches that, and keeps catching it when a row gains an icon.
        ///
        /// THE MEASUREMENT IS LOGGED when it is the one that wins, because a pane opening
        /// much wider than its Kind.Width is a row that has outgrown its design rather than
        /// a scale setting doing its job, and those should not look the same in hindsight.
        /// </summary>
        private static int WidthFor(Kind kind, IHostedPane pane)
        {
            PaneTheme theme = PaneTheme.Current();
            int scaled = Math.Max(theme.S(kind.Width), theme.S(kind.MinWidth));
            int content = Widest(pane as Control);
            if (content <= 0) return scaled;

            // The scrollbar and the section's own inset, neither of which a row knows about.
            content += 18;
            if (content <= scaled) return scaled;

            Log.Write(kind.Title + " opens at " + content + "px rather than " + scaled
                      + "px: a row in it needs the extra space");
            return content;
        }

        private static int Widest(Control control)
        {
            if (control == null) return 0;
            int widest = 0;
            var section = control as LabeledSection;
            if (section != null) widest = section.PreferredWidth;

            // PowerPlay is a list rather than a stack of rows, so it answers for itself.
            var list = control as AnimationList;
            if (list != null && list.PreferredWidth > widest) widest = list.PreferredWidth;
            foreach (Control child in control.Controls)
            {
                int need = Widest(child);
                if (need > widest) widest = need;
            }
            return widest;
        }

        /// <summary>Whether this kind already has a pane in any window we know about.</summary>
        private bool HasEntry(Kind kind)
        {
            foreach (Entry entry in _panes) if (entry.Kind == kind) return true;
            return false;
        }

        private Entry Find(object window, Kind kind)
        {
            IntPtr id = Identity(window);
            foreach (Entry entry in _panes)
            {
                if (entry.Kind != kind) continue;
                if (id != IntPtr.Zero && entry.WindowId != IntPtr.Zero)
                {
                    if (entry.WindowId == id) return entry;
                }
                else if (ReferenceEquals(entry.Window, window)) return entry;
            }
            return null;
        }

        private void ScheduleRetry()
        {
            if (_factory == null || _retry.Enabled) return;

            // A PANE THAT CAN NEVER BE CREATED MUST NOT RETRY FOR EVER. The tick calls
            // Stop() before Ensure(), so the Ensure that follows it finds the timer idle
            // and schedules a fresh twenty -- which is how one unregistered control wrote
            // an error a second into the log for as long as PowerPoint stayed open. Giving
            // up for good is right: the retry exists for a window that is not ready yet,
            // not for a control that will never exist, and the ribbon toggle still asks
            // again whenever the owner does.
            if (_gaveUp) return;
            _retriesLeft = RetryAttempts;
            _retry.Start();
        }

        private void Create(object window, Kind kind)
        {
            dynamic ctp;
            try
            {
                ctp = _factory.CreateCTP(kind.ProgId, kind.Title, window);
            }
            catch (Exception ex)
            {
                // Some builds refuse the third argument. Falling back to the active window
                // gives the same pane; it just cannot be aimed at a specific one.
                Log.Write("CreateCTP with a window failed (" + ex.Message + "); trying without");
                ctp = _factory.CreateCTP(kind.ProgId, kind.Title);
            }

            var entry = new Entry
            {
                Ctp = ctp, Window = window, WindowId = Identity(window), Kind = kind,
                Shown = kind.Wanted
            };

            try { entry.Control = ctp.ContentControl as IHostedPane; }
            catch (Exception ex) { Log.Write("ContentControl unavailable: " + ex.Message); }

            // The control is created by COM but lives in this process and this assembly, so
            // the instance it just made is ours whether or not ContentControl hands it over.
            if (entry.Control == null) entry.Control = kind.Fallback();

            if (entry.Control == null) Log.Write(kind.Title + " pane created but its control could not be reached");
            else entry.Control.Attach(_application);

            try
            {
                ctp.DockPosition = 2;       // msoCTPDockPositionRight
                int wanted = WidthFor(kind, entry.Control);
                ctp.Width = wanted;
            }
            catch (Exception ex) { Log.Write("could not set the pane's dock or width: " + ex.Message); }

            try { ctp.Visible = kind.Wanted; }
            catch (Exception ex) { Log.Error("showing the pane", ex); }

            _panes.Add(entry);
            Log.Write(kind.Title + " pane created (" + _panes.Count + " open)");
        }

        /// <summary>
        /// Pushes a pane back out to its floor if it has been dragged under it.
        ///
        /// OFFICE HAS NO MINIMUM-WIDTH SETTING FOR A CUSTOM TASK PANE. The CTP exposes
        /// Width and nothing else about sizing, and the splitter belongs to the frame
        /// Office draws around our control -- so the only way to hold a floor is to notice
        /// and undo. The pane itself does the noticing, because it is the thing that gets
        /// resized; see FormatPane.
        ///
        /// It is called AFTER the drag, never during: setting Width while the splitter is
        /// held fights the user for the mouse, and changing the window layout mid-drag is
        /// the documented way to make PowerPoint lose its capture (see Mouse). So the pane
        /// waits for the button to come up and the width snaps back then.
        /// </summary>
        internal void HoldWidth(string progId, int pixels)
        {
            Kind kind = KindOf(progId);
            if (kind == null || pixels <= 0) return;
            foreach (Entry entry in _panes)
            {
                if (entry.Kind != kind || !Alive(entry)) continue;
                try
                {
                    if ((int)entry.Ctp.Width >= pixels) continue;
                    entry.Ctp.Width = pixels;
                    Log.Write(kind.Title + " was dragged under its " + pixels
                              + "px floor and was put back");
                }
                catch (Exception ex) { Log.Write("could not hold the pane width: " + ex.Message); }
            }
        }

        /// <summary>Shows or hides one kind of pane, and remembers the answer for panes made later.</summary>
        internal void SetVisible(string progId, bool visible)
        {
            Kind kind = KindOf(progId);
            if (kind == null) return;
            kind.Wanted = visible;

            // TURNING A PANE ON THAT IS NOT BUILT YET REBUILDS THEM ALL, so the docking
            // order stays the one _kinds declares (owner, 2026-12-01: "when I launch
            // PowerAnimate it appears in the leftmost position. Then when I exit Reading
            // Mode, it relocates to the rightmost position").
            //
            // OFFICE DOCKS EACH NEW RIGHT-HAND PANE CLOSEST TO THE SLIDE, so a pane created
            // later always lands inside the ones already there -- and the position it then
            // jumps to after a reading view is not a bug, it is the order _kinds asks for,
            // arrived at late. Creating the missing one on its own cannot produce that
            // order; creating all of them again can, and the only cost is that panes blink.
            if (visible && _gaveUp == false && !Presenting() && !HasEntry(kind))
            {
                Rebuild("the " + kind.Title + " pane was turned on");
                return;
            }

            // The owner asking again is a fresh start, whatever happened last time.
            if (visible) { _gaveUp = false; EnsureForActiveWindow(); }

            foreach (Entry entry in new List<Entry>(_panes))
            {
                if (entry.Kind != kind) continue;
                entry.Shown = visible;
                try { if (Alive(entry)) entry.Ctp.Visible = visible; }
                catch (Exception ex) { Log.Error("SetVisible", ex); }
            }
        }

        /// <summary>
        /// Throws every pane away and builds them again, for a setting that is read when a
        /// control is CONSTRUCTED rather than when it paints.
        ///
        /// WHY NOT ApplyTheme, WHICH ALREADY EXISTS. That path repaints in new colors, and
        /// it is the right answer for a color. The button scale is not a color: it decides
        /// how tall a row is and what size font a control was given, and most of those are
        /// fixed at construction -- so re-theming in place would leave 33px icons in 22px
        /// rows, which is worse than not offering the setting at all. Rebuilding is the
        /// honest implementation of "this takes effect now".
        ///
        /// WHICH PANES WERE ON SCREEN IS PRESERVED, because Kind.Wanted already records it
        /// and EnsureForActiveWindow already honours it. Nothing about the owner's layout is
        /// lost except the sections they had collapsed, and those are stored per section in
        /// the registry rather than in the control.
        ///
        /// NOT DURING A SLIDE SHOW. Creating and deleting task panes against a half-shut
        /// object model is the documented way to get answers about a state that no longer
        /// exists; the ribbon is not reachable mid-show anyway, so this is belt and braces.
        /// </summary>
        internal void Rebuild(string why)
        {
            if (Presenting()) { Log.Write("not rebuilding the panes during a slide show"); return; }

            Log.Write("rebuilding the panes: " + why);
            foreach (Entry entry in new List<Entry>(_panes))
            {
                try { if (entry.Control != null) entry.Control.Detach(); }
                catch (Exception ex) { Log.Error("Rebuild (detach)", ex); }

                try { if (Alive(entry)) entry.Ctp.Delete(); }
                catch (Exception ex) { Log.Error("Rebuild (delete)", ex); }

                // The same reason Dispose does this: a reference we keep is a reason
                // PowerPoint cannot exit, and this project has already lost a day to one.
                try { if (entry.Ctp != null) Marshal.ReleaseComObject(entry.Ctp); }
                catch { }
            }
            _panes.Clear();

            _gaveUp = false;        // a deliberate rebuild is a fresh start, as SetVisible says
            EnsureForActiveWindow();
        }

        internal bool IsVisible(string progId)
        {
            Kind kind = KindOf(progId);
            if (kind == null) return false;
            foreach (Entry entry in _panes)
            {
                if (entry.Kind != kind) continue;
                try { if (Alive(entry) && (bool)entry.Ctp.Visible) return true; }
                catch { }
            }
            return false;
        }

        private Kind KindOf(string progId)
        {
            foreach (Kind kind in _kinds) if (kind.ProgId == progId) return kind;
            return null;
        }

        /// <summary>Refreshes every pane, after an event says something moved.</summary>
        internal void Refresh()
        {
            // WindowSelectionChange arrives on the mouse DOWN, so this runs inside
            // PowerPoint's own click handling with the button still held. Reading the
            // object model from in there is the other half of the stuck-shape bug above.
            // Skipping is safe because each pane also polls: the refresh lands within
            // 300ms of the button coming up, and the owner cannot have changed the
            // selection again in the meantime without releasing it.
            // MEASURED 2026-11-30: THIS IS THE ONE THAT MATTERED. The fix went in with
            // three guards and the stuck shape stopped; the log then showed the pane-docking
            // guard had never once fired, so the resize was never the cause -- reading the
            // object model from inside PowerPoint's mouse-down was. It also explains both
            // halves of the report at once: the event fires on every click that changes the
            // selection, and the FIRST read of a session is by far the slowest it will ever
            // be (nothing is JIT-compiled and no shape has been read yet), which is why the
            // first click always stuck and later ones only sometimes did.
            if (Mouse.Busy("the selection-change refresh")) return;

            foreach (Entry entry in _panes)
            {
                try { if (entry.Control != null) entry.Control.RefreshFromSelection(); }
                catch (Exception ex) { Log.Error("PaneHost.Refresh", ex); }
            }
        }

        /// <summary>
        /// Stops the panes looking at PowerPoint while a slide show runs. The object model
        /// rejects most calls then, so polling would be a steady drip of failures.
        /// </summary>
        /// <summary>
        /// A slide show has started or finished -- and READING VIEW IS A SLIDE SHOW, which
        /// is what makes this the right place for the owner's report of 2026-12-01: "When I
        /// enter Reading Mode, all PowerPane panels should be temporarily hidden. Currently
        /// they stay visible."
        ///
        /// THEY STAYED BECAUSE NOTHING EVER HID THEM. This method only ever stopped the
        /// polling, which was the half that mattered while the object model is shut --
        /// Office hides its OWN task panes for a reading view and leaves a custom one
        /// exactly where it was, sitting beside a presentation being read.
        ///
        /// WHAT IS RESTORED IS Entry.Shown, the last state seen OUTSIDE a show. It used to be
        /// Kind.Wanted, described here as the same thing by construction, and it was not:
        /// a pane closed from its own X left Wanted true, so every show brought it back.
        /// The live Visible is still not read here, because entering a reading view twice
        /// would restore the hidden state from the first time round and the panes would
        /// never come back -- which is also why a second call with the same answer returns.
        ///
        /// The restore walks the panes in CREATION order, which is the canonical one, on the
        /// chance that Office re-docks as it re-shows -- see the ordering note on
        /// <see cref="SetVisible"/>.
        /// </summary>
        internal void Suspend(bool suspended)
        {
            if (_suspended == suspended) return;
            _suspended = suspended;
            _quiet = 0;

            foreach (Entry entry in _panes)
            {
                try { if (entry.Control != null) entry.Kind.Polling(entry.Control, !suspended); }
                catch (Exception ex) { Log.Error("PaneHost.Suspend", ex); }

                try { if (Alive(entry)) entry.Ctp.Visible = !suspended && entry.Shown; }
                catch (Exception ex) { Log.Write("hiding a pane for the slide show: " + ex.Message); }
            }
            Log.Write(suspended ? "panes hidden for the slide show or reading view"
                                : "panes restored after the slide show or reading view");
        }

        private void Prune()
        {
            for (int i = _panes.Count - 1; i >= 0; i--)
                if (!Alive(_panes[i])) _panes.RemoveAt(i);

            RemoveOrphans();
        }

        /// <summary>The identity of every open document window, or null when it could not be read.</summary>
        private List<IntPtr> LiveWindows()
        {
            var live = new List<IntPtr>();
            try
            {
                foreach (object window in _application.Windows)
                {
                    IntPtr id = Identity(window);
                    if (id != IntPtr.Zero) live.Add(id);
                }
            }
            catch (Exception ex)
            {
                Log.Write("could not read the window list, so nothing was concluded from it: " + ex.Message);
                return null;
            }
            return live.Count == 0 ? null : live;     // believe nothing from an empty answer
        }

        /// <summary>
        /// Deletes panes whose document window is GONE.
        ///
        /// `Alive` only asks whether the pane object still answers, and an orphaned pane
        /// answers perfectly well -- it just has no window left to belong to, so it sits on
        /// screen for ever. That is the other half of the Reading View duplication: the old
        /// pair was never cleaned up, so each toggle added a pair to the ones already there.
        ///
        /// A pane is an orphan only when the window list was read SUCCESSFULLY and the
        /// window is not in it. If PowerPoint will not answer -- mid-slide-show, say -- this
        /// does nothing at all, because deleting a pane the owner is using is far worse than
        /// leaving a stale one for another second.
        /// </summary>
        private void RemoveOrphans()
        {
            List<IntPtr> live = LiveWindows();
            if (live == null) return;

            for (int i = _panes.Count - 1; i >= 0; i--)
            {
                Entry entry = _panes[i];
                if (entry.WindowId == IntPtr.Zero || live.Contains(entry.WindowId)) continue;

                Log.Write("removing an orphaned " + entry.Kind.Title + " pane: its window is gone");
                try { if (entry.Control != null) entry.Control.Detach(); }
                catch (Exception ex) { Log.Error("detaching an orphaned pane", ex); }
                try { entry.Ctp.Delete(); }
                catch (Exception ex) { Log.Error("deleting an orphaned pane", ex); }
                try { Marshal.ReleaseComObject(entry.Ctp); }
                catch { }
                _panes.RemoveAt(i);
            }
        }

        /// <summary>
        /// True while a slide show -- Reading View included, which IS a slide show in a
        /// window -- is on screen. Nothing is created or destroyed then: the object model is
        /// half shut and every answer it gives is about a transient state.
        /// </summary>
        private bool Presenting()
        {
            return ShowOnScreen() == true;
        }

        /// <summary>
        /// A pane whose window has closed is a dead COM object: touching it throws. This is
        /// the cheapest question that finds out.
        /// </summary>
        private static bool Alive(Entry entry)
        {
            if (entry == null || entry.Ctp == null) return false;
            try { bool ignored = (bool)entry.Ctp.Visible; return true; }
            catch { return false; }
        }

        public void Dispose()
        {
            try { _retry.Stop(); _retry.Dispose(); } catch { }
            try { _settle.Stop(); _settle.Dispose(); } catch { }
            try { _observe.Stop(); _observe.Dispose(); } catch { }

            foreach (Entry entry in _panes)
            {
                try { if (entry.Control != null) entry.Control.Detach(); }
                catch (Exception ex) { Log.Error("PaneHost.Dispose (detach)", ex); }

                try { if (Alive(entry)) entry.Ctp.Delete(); }
                catch (Exception ex) { Log.Error("PaneHost.Dispose (delete)", ex); }

                // Every pane is a reference Office handed us, and a reference we keep is a
                // reason PowerPoint cannot exit. This project has already lost a day to one.
                try { if (entry.Ctp != null) Marshal.ReleaseComObject(entry.Ctp); }
                catch { }
            }
            _panes.Clear();

            if (_factory != null)
            {
                try { Marshal.ReleaseComObject(_factory); } catch { }
                _factory = null;
            }
            Log.Write("task panes released");
        }
    }
}
