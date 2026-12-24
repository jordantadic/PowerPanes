using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PowerPanes.AddIn.Interop;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// PowerMove: everything about a deck that MOVES -- animations, transitions, PowerPath
    /// and PowerPause -- in one pane, where PowerPoint spreads it across the Animations,
    /// Transitions and Playback tabs and a task pane of its own.
    ///
    /// IT READS THE SLIDE, NOT JUST THE SELECTION, and that is the difference between this
    /// pane and PowerProperties. A transition belongs to the slide and has to be editable
    /// with nothing selected at all, so the reading this pane hands its sections carries
    /// the slide, the number of slides selected, and the slide's video.
    ///
    /// COM-VISIBLE ON PURPOSE, like the other two panes: Office creates it through
    /// CoCreateInstance from the ProgID given to ICTPFactory.CreateCTP, so it has to be
    /// registered as an ActiveX control. tools\install.ps1 does that by hand.
    /// </summary>
    [ComVisible(true)]
    [Guid("B2C74E19-5A38-41D7-8E60-9F43A17C2B85")]
    [ProgId(ProgIdName)]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IHostedPane))]
    public class MovePane : UserControl, IHostedPane
    {
        internal const string ProgIdName = "PowerPanes.MovePane";

        /// <summary>The most recent instance, for when ContentControl cannot be reached.</summary>
        internal static MovePane Latest;

        /// <summary>Scaled, like everything else drawn here -- see SelectionPane.</summary>
        private int CaptionHeight { get { return _theme.S(32); } }

        /// <summary>See <see cref="FormatPane"/>: the panes drop-down, at both ends.</summary>
        private int MenuGutter
        {
            // The fold buttons at the other end are the wider of the two.
            get
            {
                return Math.Max(_theme.S(PaneMenu.Wide + 4),
                                _fold == null ? 0 : _fold.Width + _theme.S(10));
            }
        }

        private static readonly Font CaptionFont =
            new Font("Segoe UI Semibold", 10.5f, FontStyle.Bold);

        private readonly PaneTheme _theme;
        private readonly ScrollHost _scroll;

        /// <summary>
        /// This pane's sections make their own tips; this one is for the panes drop-down,
        /// which is the first thing on PowerMove that belongs to the pane rather than to a
        /// section.
        /// </summary>
        private readonly ToolTip _tip;
        private readonly PaneMenu _panes;
        private readonly FoldStrip _fold;
        private readonly List<Section> _sections = new List<Section>();
        private readonly List<bool> _applies = new List<bool>();
        private readonly List<IFormatSection> _bodies = new List<IFormatSection>();
        private readonly Timer _poll;

        /// <summary>Selection shapes already written to the log. See <see cref="Note"/>.</summary>
        private readonly HashSet<string> _noted = new HashSet<string>();

        private dynamic _application;
        private string _caption = "Open a slide";
        private bool _restacking;

        public MovePane()
        {
            _theme = PaneTheme.Current();
            BackColor = _theme.Background;
            Font = new Font("Segoe UI", 9f);
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.UserPaint, true);

            _scroll = new ScrollHost(_theme);
            Controls.Add(_scroll);

            _tip = Tips.New(_theme);

            // EVERY PANE CARRIES THE WHOLE LIST (owner, 2026-12-04): "All four panes should
            // be in each drop-down on each pane - that way, no matter which ones are
            // open/closed, the user can toggle all panes."
            _panes = new PaneMenu(_theme, _tip);
            Controls.Add(_panes);

            _fold = FoldStrip.ForSections(_theme, _tip, FoldAll);
            Controls.Add(_fold);

            // ORDERED BY HOW OFTEN THEY ARE REACHED FOR, not by the order of the workflow
            // (owner's call, 2026-11-30). It used to run video, transition, animation,
            // PowerPath -- the order a deck gets BUILT in -- which put the section used on
            // nearly every slide at the bottom and the one used on a handful of slides at
            // the top. Transition first now, then the two PowerPanes inventions, which also
            // keeps the pair that needs explaining together.
            //
            // THE ANIMATIONS SECTION USED TO HEAD THIS LIST AND IS GONE (owner, 2026-12-04):
            // "we can remove the Animations section from the Move pane entirely now that we
            // have a Play pane". PowerPlay does the same job with the whole pane to do it
            // in, so what was left here was a second, smaller way to do one thing two ways.
            // AnimationSection and AnimationPicker went with it; AnimationList did not,
            // because PowerPlay is built on it.
            //
            // Each section is passed as something to BUILD rather than as something built,
            // so that a constructor which throws is caught here. Handing in `new
            // PauseSection(...)` would run that constructor before Add was even entered,
            // and the catch inside it would never see the exception.
            Add("transition", "Transition", delegate { return new TransitionSection(_theme); }, true);
            Add("path", "PowerPath", delegate { return new PathSection(_theme); }, false);
            Section pause =
                Add("video", "PowerPause", delegate { return new PauseSection(_theme); }, true);

            // PowerPause is a word this add-in made up, so the title has to say what it is
            // for. The registry key behind that section is still "video", on purpose:
            // renaming it would forget whether the owner keeps it open.
            if (pause != null)
                pause.SetTitleTip(Tips.Write("PowerPause",
                    "Custom tools that take a single embedded video and split it across"
                    + " several slides, so the video pauses at the points you choose.",
                    "When it pauses, just click next and it carries on playing from where"
                    + " it left off.",
                    "Mark the pause points with Add Bookmark, then Split at Bookmarks."
                    + " Merge Videos/Slides puts them back together."));

            // A POLL MUST NOT REACH INTO POWERPOINT WHILE A MOUSE BUTTON IS HELD --
            // see Mouse.ButtonDown for what that costs. A 300ms tick lands inside an
            // ordinary click often enough to matter, and the object model does not hand
            // back a half-finished drag anyway, so a skipped tick costs nothing: the
            // next one is 300ms behind it and the selection cannot have moved on
            // without the button coming up first.
            _poll = new Timer { Interval = 300 };
            _poll.Tick += delegate
            {
                // Whether a task pane is on screen is Office's own answer and has
                // nothing to do with the slide, so it is read even while a mouse button is
                // held. It is what keeps the ribbon's toggles honest -- see PaneMenu.
                if (_panes != null) _panes.Sync();
                if (!Mouse.Busy("the PowerMove poll")) RefreshFromSelection();
            };

            Latest = this;
        }

        /// <summary>
        /// Adds a section, and SURVIVES ONE THAT WILL NOT BUILD.
        ///
        /// Office creates this pane through CoCreateInstance, so anything thrown out of
        /// this constructor reaches it as "Unable to create specified ActiveX control" --
        /// a message that names neither the pane nor the section nor the line, and leaves
        /// the whole pane missing. One mis-ordered line in PathSection cost a full
        /// build-and-install cycle to find exactly that way.
        ///
        /// So a section that throws is logged BY NAME and left out, and the other three
        /// still open. A pane with three sections and a log line beats no pane and a
        /// generic COM error every time.
        /// </summary>
        private Section Add(string name, string title, Func<Control> make, bool openByDefault)
        {
            try { return AddOrThrow(name, title, make(), openByDefault); }
            catch (Exception ex) { Log.Error("building the " + title + " section", ex); return null; }
        }

        private Section AddOrThrow(string name, string title, Control body, bool openByDefault)
        {
            var section = new Section(_theme, name, title, body, openByDefault);
            section.Toggled += delegate { Restack(); };
            body.SizeChanged += delegate { Restack(); };

            // Asked for by casting, so a section with nothing to put in its header says
            // nothing about it -- the same arrangement the Format pane uses.
            var header = body as ISectionHeader;
            if (header != null) section.SetHeader(header.HeaderControl);

            _sections.Add(section);
            _applies.Add(true);
            _bodies.Add((IFormatSection)body);
            _scroll.Content.Controls.Add(section);
            return section;
        }

        // ---------------- IHostedPane ----------------

        public void Attach(object application)
        {
            try
            {
                _application = application;
                _poll.Start();
                RefreshFromSelection();
                Log.Write("move pane attached");
            }
            catch (Exception ex) { Log.Error("MovePane.Attach", ex); }
        }

        public void Detach()
        {
            try { _poll.Stop(); _application = null; }
            catch (Exception ex) { Log.Error("MovePane.Detach", ex); }
        }

        internal void SetPolling(bool on)
        {
            if (on) _poll.Start(); else _poll.Stop();
        }

        public void RefreshFromSelection()
        {
            if (_application == null) return;

            ShapeContext context;
            try { context = ReadSelection(); }
            catch (COMException)
            {
                // PowerPoint rejects calls while a dialog is up or a show is running.
                return;
            }
            catch (Exception ex) { Log.Error("MovePane.RefreshFromSelection", ex); return; }
            context.Application = _application;

            if (context.Caption != _caption)
            {
                _caption = context.Caption;
                Invalidate(new Rectangle(0, 0, Width, CaptionHeight));
            }

            bool changed = false;
            for (int i = 0; i < _bodies.Count; i++)
            {
                bool applies = _bodies[i].AppliesTo(context);
                if (_applies[i] != applies)
                {
                    _applies[i] = applies;
                    _sections[i].Visible = applies;
                    changed = true;
                }
                if (applies) _bodies[i].Read(context);
            }
            if (changed) Restack();
        }

        /// <summary>
        /// What is on screen: the slide first, the selection second.
        ///
        /// NOTE THE ORDER OF THE TWO FAILURES. A window with no slide -- the start screen --
        /// is not the same as a slide with nothing selected, and the sections need to tell
        /// them apart: Transition works on the second and cannot work on the first.
        /// </summary>
        private ShapeContext ReadSelection()
        {
            dynamic window = _application.ActiveWindow;
            if (window == null) return ShapeContext.Empty();

            var context = new ShapeContext { HasSelection = false, Caption = "Open a slide" };

            dynamic slide = null;
            try { slide = window.View.Slide; }
            catch { /* the start screen, or a view with no slide */ }
            if (slide == null) return context;

            context.Slide = slide;
            int index;
            context.SlideIndex = Om.TryInt(delegate { return slide.SlideIndex; }, out index) ? index : 0;
            context.SelectedSlides = SelectedSlideCount(window);
            context.Video = SingleVideo(slide);
            context.Caption = "Slide " + context.SlideIndex;

            dynamic selection = window.Selection;
            int type;
            if (!Om.TryInt(delegate { return selection.Type; }, out type))
            { Note("Selection.Type could not be read"); return context; }
            if (type != 2 && type != 3)                     // shapes, or a caret in a shape
            { Note("Selection.Type " + type + ", so no shape"); return context; }

            dynamic range;
            try { range = selection.ShapeRange; }
            catch { Note("Selection.Type " + type + " but ShapeRange refused"); return context; }
            int count;
            if (!Om.TryInt(delegate { return range.Count; }, out count) || count < 1)
            { Note("Selection.Type " + type + " but ShapeRange.Count is not a number"); return context; }
            if (count != 1) Note("Selection.Type " + type + ", " + count + " shapes");

            context.Range = range;
            context.First = range[1];
            context.Count = count;
            context.HasSelection = true;
            context.Caption = count == 1 ? (string)context.First.Name
                                         : count + " shapes selected";
            return context;
        }

        /// <summary>
        /// Writes down, ONCE PER DISTINCT ANSWER, what PowerPoint said the selection was
        /// whenever it is not a single shape.
        ///
        /// WHY THIS EXISTS. The owner reported on 2026-11-30 that clicking one of several
        /// animations in PowerPoint's Animation Pane grays the Animations section out --
        /// and the section hides for exactly one reason, which is AppliesTo wanting
        /// HasSelection and Count == 1. Which of the ways that can fail is happening is a
        /// question with several plausible answers (the selection emptying, becoming a text
        /// range, ShapeRange refusing) and guessing between them is precisely the mistake
        /// the stuck-shape bug earlier the same day was fixed by NOT making: three guards
        /// shipped at once, the plausible one turned out never to have fired, and only the
        /// log said so.
        ///
        /// IT IS CAPPED AND DEDUPLICATED because this is on the 300ms poll. Clicking an
        /// empty slide is a legitimate "no shape" and would otherwise write a line every
        /// third of a second; one line per distinct answer, twelve answers at most, costs
        /// nothing and still catches the one that matters.
        /// </summary>
        private void Note(string what)
        {
            if (_noted.Count >= 12 || !_noted.Add(what)) return;
            Log.Write("selection: " + what);
        }

        private static int SelectedSlideCount(dynamic window)
        {
            try { return (int)window.Selection.SlideRange.Count; }
            catch { return 1; }     // a shape selection answers one slide, which is true
        }

        /// <summary>
        /// The slide's video, when it has exactly one.
        ///
        /// Exactly one on purpose: Split at Bookmarks has never been able to say which
        /// video it means on a slide holding two, and the PowerPause section hides itself
        /// rather than guessing.
        /// </summary>
        private static dynamic SingleVideo(dynamic slide)
        {
            try
            {
                dynamic found = null;
                int count = (int)slide.Shapes.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic shape = slide.Shapes[i];
                    int type;
                    if (!Om.TryInt(delegate { return shape.Type; }, out type)) continue;
                    if (type != 16) continue;               // msoMedia
                    int media;
                    if (!Om.TryInt(delegate { return shape.MediaType; }, out media)) continue;
                    if (media != 3) continue;               // ppMediaTypeMovie
                    if (found != null) return null;         // two videos: no answer
                    found = shape;
                }
                return found;
            }
            catch { return null; }
        }

        // ---------------- layout ----------------

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            int wide = _theme.S(PaneMenu.Wide), high = _theme.S(PaneMenu.High);
            _panes.SetBounds(ClientSize.Width - wide - _theme.S(6),
                             (CaptionHeight - high) / 2, wide, high);
            _fold.Place(_theme, CaptionHeight);
            _scroll.SetBounds(0, CaptionHeight, ClientSize.Width,
                              Math.Max(0, ClientSize.Height - CaptionHeight));
            Restack();
        }

        /// <summary>
        /// Opens or folds every section at once.
        ///
        /// Each section remembers its own state as it changes, exactly as if it had been
        /// clicked, so this survives a restart. Sections hidden because they do not apply to
        /// what is selected are included: "all" that skipped the ones out of sight would
        /// look broken the moment one of them came back.
        ///
        /// Restacked ONCE, at the end. Every section asks for a restack when it moves, and
        /// eight of those in a row is eight layouts of the whole pane, visibly.
        /// </summary>
        private void FoldAll(bool open)
        {
            _restacking = true;
            try { foreach (Section section in _sections) section.Expanded = open; }
            finally { _restacking = false; }
            Restack();
        }

        private void Restack()
        {
            if (_restacking) return;
            _restacking = true;
            try
            {
                // Five passes, the same as the Format pane and for the same reason: a
                // section's height depends on its width, telling the host the content
                // height can make the scrollbar appear, and that changes the width again.
                for (int pass = 0; pass < 5; pass++)
                {
                    int width = _scroll.ContentWidth;
                    int y = 0;
                    bool settled = true;
                    for (int i = 0; i < _sections.Count; i++)
                    {
                        Section section = _sections[i];
                        if (!_applies[i]) continue;
                        int height = section.PreferredHeight;
                        if (section.Top != y || section.Height != height || section.Width != width)
                            settled = false;
                        section.SetBounds(0, y, width, height);
                        y += height + 2;
                    }
                    _scroll.SetContentHeight(y);
                    if (settled && width == _scroll.ContentWidth) break;
                }
            }
            finally { _restacking = false; }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(_theme.Background);
            TextRenderer.DrawText(g, _caption, CaptionFont,
                new Rectangle(MenuGutter, 0,
                              Math.Max(20, ClientSize.Width - MenuGutter * 2),
                              CaptionHeight - 3),
                _theme.Text,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter
                | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _poll.Dispose(); } catch { }
                try { _tip.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }
    }
}
