using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PowerPanes.AddIn.Interop;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// The Format pane: the parts of PowerPoint's Format Shape pane worth keeping, in one
    /// place, with the rest left out.
    ///
    /// It reads the selection ONCE per poll and hands the same reading to every section, so
    /// all four are describing the same instant and no section has to know how selection
    /// works. A section that does not apply -- Text Box on a group -- hides itself entirely
    /// rather than graying out, because an empty row that can never be filled is just a
    /// thing to scroll past.
    ///
    /// COM-VISIBLE ON PURPOSE. Office creates this through CoCreateInstance from the ProgID
    /// handed to ICTPFactory.CreateCTP, so it has to be registered as an ActiveX control --
    /// which is the one part of a custom task pane that tools\install.ps1 does by hand.
    /// </summary>
    [ComVisible(true)]
    [Guid("D9A47F21-3C68-4E5A-9B74-2F8E1C6A5D30")]
    [ProgId(ProgIdName)]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IHostedPane))]
    public class FormatPane : UserControl, IHostedPane
    {
        internal const string ProgIdName = "PowerPanes.FormatPane";

        /// <summary>
        /// The most recently created instance. ContentControl is the proper way to reach the
        /// control after CreateCTP, but it crosses COM, so this is kept as a fallback: both
        /// the pane and the add-in live in the same process and the same assembly.
        /// </summary>
        internal static FormatPane Latest;

        /// <summary>Scaled, like everything else drawn here -- see SelectionPane.</summary>
        private int CaptionHeight { get { return _theme.S(32); } }

        /// <summary>
        /// The room the panes drop-down takes out of the caption row, kept at BOTH ends so
        /// the shape's name stays centred on the pane rather than centred on what is left.
        /// </summary>
        private int MenuGutter
        {
            // The fold buttons at the other end are the wider of the two.
            get
            {
                return Math.Max(_theme.S(PaneMenu.Wide + 4),
                                _fold == null ? 0 : _fold.Width + _theme.S(10));
            }
        }

        // The theme's ten colors cost ten COM calls, and they change about as often as
        // somebody changes the deck's design. Reading them every 300ms would be the most
        // expensive thing this pane does, for the least reason.
        private const int ThemeEveryNReads = 40;

        private readonly PaneTheme _theme;
        private readonly ScrollHost _scroll;
        /// <summary>
        /// The narrowest this pane may be dragged, in logical pixels, MEASURED BY THE OWNER
        /// rather than derived: 2026-12-04, "285 pixels is the ideal width of the
        /// Properties Pane". PaneHost reads it as this kind's floor and also as the floor
        /// for the width it OPENS at -- a pane that opens narrower than it can be dragged
        /// to would be a contradiction visible on the first launch.
        /// </summary>
        internal const int FloorWidth = 285;

        private readonly PaneMenu _panes;
        private readonly FoldStrip _fold;

        /// <summary>
        /// Fires after the pane has been dragged narrower than its floor, to put it back.
        /// See <see cref="PaneHost.HoldWidth"/> for why this waits rather than acting on
        /// the resize itself.
        /// </summary>
        private readonly Timer _narrow;
        private readonly ToolTip _tip;
        private readonly List<Section> _sections = new List<Section>();

        /// <summary>
        /// Whether each section BELONGS on screen. Not Section.Visible, which reports
        /// EFFECTIVE visibility: while the pane itself has not been shown yet, every
        /// section answers false, so the stacking pass skipped all of them and reported
        /// the content as zero pixels tall. That is harmless with a scrollbar the system
        /// manages and wrong with one we manage, since nothing then knows the content
        /// overflows. Third time this property has cost something here.
        /// </summary>
        private readonly List<bool> _applies = new List<bool>();
        private readonly List<IFormatSection> _bodies = new List<IFormatSection>();
        private readonly Timer _poll;

        private dynamic _application;
        private string _caption = "Select an object";
        private bool _hasSelection;
        private bool _restacking;
        private int _readCount;
        private Color[] _themeColors;

        // The name of what is selected is the one thing on this pane that answers "am I
        // formatting the thing I think I am", so it is set in larger, heavier type and
        // centered rather than tucked into the corner in the body font.
        private static readonly Font CaptionFont = new Font("Segoe UI Semibold", 10.5f, FontStyle.Bold);

        public FormatPane()
        {
            _theme = PaneTheme.Current();
            BackColor = _theme.Background;
            Font = new Font("Segoe UI", 9f);
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.UserPaint, true);

            _scroll = new ScrollHost(_theme);
            Controls.Add(_scroll);

            _tip = Tips.New(_theme);

            // THE PANE SWITCHES ARE A DROP-DOWN NOW, not a strip of three big tiles across
            // the top. The owner, 2026-12-04, having asked for the strip the day before and
            // then seen it: "Pane toggle just don't need to take up that much space." It
            // cost 58 pixels above the first section; this costs none, because it sits in
            // the caption row that was already there. See PaneMenu.
            _panes = new PaneMenu(_theme, _tip);
            Controls.Add(_panes);

            _fold = FoldStrip.ForSections(_theme, _tip, FoldAll);
            Controls.Add(_fold);

            Add("paint", "Copy & Paste", new PainterSection(_theme), false);
            Add("shapes", "Shapes", new ShapesSection(_theme), false);
            Add("size", "Size & Position", new SizePositionSection(_theme), true);
            Add("grid", "PowerGrid", new GridSection(_theme), false);
            Add("fill", "Fill", new FillSection(_theme), false);
            Add("line", "Line", new LineSection(_theme), false);
            // Text last, under Fill and Line: a shape's shell before its words. The box
            // comes before what is in it.
            Add("textbox", "Text Layout", new TextBoxSection(_theme), false);
            Add("text", "Text Format", new TextSection(_theme), false);

            // AfterShapeSizeChange covers a resize, and nothing at all covers a drag, an
            // arrow-key nudge, an undo, or anybody changing a fill from the ribbon. Rather
            // than hunt for events that do not exist, the pane simply looks.
            // A POLL MUST NOT REACH INTO POWERPOINT WHILE A MOUSE BUTTON IS HELD --
            // see Mouse.ButtonDown for what that costs. A 300ms tick lands inside an
            // ordinary click often enough to matter, and the object model does not hand
            // back a half-finished drag anyway, so a skipped tick costs nothing: the
            // next one is 300ms behind it and the selection cannot have moved on
            // without the button coming up first.
            // 200ms: long enough that it never lands in the middle of a drag the owner is
            // still making, short enough that the snap back reads as part of letting go.
            _narrow = new Timer { Interval = 200 };
            _narrow.Tick += delegate
            {
                // Still holding the splitter: let go first. Checked rather than assumed,
                // because a drag can easily outlast one tick.
                if (Mouse.ButtonDown) return;
                _narrow.Stop();
                int floor = _theme.S(FloorWidth);
                if (floor <= 0 || ClientSize.Width >= floor) return;
                Action<string, int> hold = Connect.HoldPaneWidth;
                if (hold != null) hold(FormatPane.ProgIdName, floor);
            };

            _poll = new Timer { Interval = 300 };
            _poll.Tick += delegate
            {
                // THE PANES ARE READ EVEN WHILE THE MOUSE IS DOWN. Mouse.Busy guards reads
                // of the SELECTION, which is what a half-finished drag corrupts; whether a
                // task pane is on screen is answered by Office's own CTP collection and has
                // nothing to do with the slide. Skipping it would mean the ribbon's own
                // toggles sat wrong for as long as a button was held.
                if (_panes != null) _panes.Sync();
                if (!Mouse.Busy("the PowerProperties poll")) RefreshFromSelection();
            };

            Latest = this;
        }

        private void Add(string name, string title, Control body, bool openByDefault)
        {
            var section = new Section(_theme, name, title, body, openByDefault);
            var header = body as ISectionHeader;
            if (header != null) section.SetHeader(header.HeaderControl);
            section.Toggled += delegate { Restack(); };
            body.SizeChanged += delegate { Restack(); };
            _sections.Add(section);
            _applies.Add(true);
            _bodies.Add((IFormatSection)body);
            _scroll.Content.Controls.Add(section);
        }

        // ---------------- IHostedPane ----------------

        public void Attach(object application)
        {
            try
            {
                _application = application;
                _poll.Start();
                RefreshFromSelection();
                Log.Write("format pane attached");
            }
            catch (Exception ex) { Log.Error("FormatPane.Attach", ex); }
        }

        public void Detach()
        {
            try { _poll.Stop(); _application = null; }
            catch (Exception ex) { Log.Error("FormatPane.Detach", ex); }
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
                // PowerPoint rejects calls while a dialog is up or a slide show is running.
                // Ordinary, and not worth a log entry every 300 milliseconds.
                return;
            }
            catch (Exception ex) { Log.Error("FormatPane.RefreshFromSelection", ex); return; }
            context.Application = _application;

            if (context.Caption != _caption || context.HasSelection != _hasSelection)
            {
                _caption = context.Caption;
                _hasSelection = context.HasSelection;
                Invalidate(new Rectangle(0, 0, Width, CaptionHeight));
            }

            bool shapeChanged = false;
            for (int i = 0; i < _bodies.Count; i++)
            {
                bool applies = _bodies[i].AppliesTo(context);
                if (_applies[i] != applies)
                {
                    _applies[i] = applies;
                    _sections[i].Visible = applies;
                    shapeChanged = true;
                }
                if (applies) _bodies[i].Read(context);
            }
            if (shapeChanged) Restack();
        }

        private ShapeContext ReadSelection()
        {
            dynamic window = _application.ActiveWindow;
            dynamic selection = window.Selection;
            int type = (int)selection.Type;

            // 2 is shapes; 3 is text, which means the caret is inside a shape -- and the
            // shape it is inside is exactly the one somebody would want to format.
            if (type != 2 && type != 3) return ShapeContext.Empty();

            dynamic range = selection.ShapeRange;
            int count = (int)range.Count;
            if (count < 1) return ShapeContext.Empty();

            dynamic first = range[1];
            dynamic page = window.Presentation.PageSetup;

            var context = new ShapeContext
            {
                Range = range,
                First = first,
                Count = count,
                HasSelection = true,
                Caption = count == 1 ? (string)first.Name : count + " shapes selected",
                SlideWidth = (double)(float)page.SlideWidth,
                SlideHeight = (double)(float)page.SlideHeight
            };

            double hasText;
            context.HasTextFrame = Om.TryNumber(delegate { return first.HasTextFrame; }, out hasText)
                                   && hasText != 0;
            double shapeType;
            bool knownType = Om.TryNumber(delegate { return first.Type; }, out shapeType);
            context.IsGroup = knownType && (int)shapeType == 6;   // msoGroup

            double connector;
            bool isConnector = Om.TryNumber(delegate { return first.Connector; }, out connector)
                               && connector != 0;
            // msoLine is 9 and msoFreeform is 5; both have ends an arrowhead can sit on.
            context.CanHaveArrowheads = isConnector
                                        || (knownType && ((int)shapeType == 9 || (int)shapeType == 5));

            if (_themeColors == null || _readCount % ThemeEveryNReads == 0)
                _themeColors = ReadThemeColors(window);
            _readCount++;
            context.ThemeColors = _themeColors;

            return context;
        }

        /// <summary>
        /// The deck's ten theme colors, in the order the color grid shows them.
        ///
        /// Two enums are in play and they do NOT agree: a shape's ObjectThemeColor calls
        /// Background 1 "14" while the theme's own scheme calls it "2". Reading with the
        /// writing enum returns the wrong colors without failing.
        /// </summary>
        private Color[] ReadThemeColors(dynamic window)
        {
            var colors = new Color[ColorGrid.ColumnCount];
            for (int i = 0; i < colors.Length; i++) colors[i] = Color.Gray;
            try
            {
                dynamic scheme = window.Presentation.Designs[1].SlideMaster.Theme.ThemeColorScheme;
                for (int i = 0; i < colors.Length; i++)
                {
                    Color color;
                    int index = ColorGrid.SchemeIndexFor(i);
                    if (Om.TryColor(delegate { return scheme.Colors(index).RGB; }, out color))
                        colors[i] = color;
                }
            }
            catch (Exception ex) { Log.Error("reading the theme colors", ex); }
            return colors;
        }

        // ---------------- layout ----------------

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            // A WIDTH FLOOR THE OWNER ASKED FOR, AND OFFICE HAS NO SETTING FOR IT.
            // The pane is what gets resized, so the pane is what notices; the putting back
            // belongs to PaneHost, which is the only thing holding the CTP. See both.
            if (_narrow != null && ClientSize.Width > 0
                && ClientSize.Width < _theme.S(FloorWidth))
            {
                _narrow.Stop();
                _narrow.Start();
            }

            int wide = _theme.S(PaneMenu.Wide), high = _theme.S(PaneMenu.High);
            _panes.SetBounds(ClientSize.Width - wide - _theme.S(6),
                             (CaptionHeight - high) / 2, wide, high);
            _fold.Place(_theme, CaptionHeight);
            int top = CaptionHeight;
            _scroll.SetBounds(0, top, ClientSize.Width, Math.Max(0, ClientSize.Height - top));
            Restack();
        }

        /// <summary>
        /// Office sizes the pane before it shows it, so the first stacking pass happens
        /// against a pane nobody can see. Harmless for the layout, but the scroll host
        /// learns the content height from that pass -- so it is done again once there is
        /// something on screen.
        /// </summary>
        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (Visible) Restack();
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

        /// <summary>
        /// Stacks the visible sections top to bottom. Guarded, because setting a section's
        /// width makes its body re-layout, which changes the body's height, which asks for
        /// another restack -- and without the guard that is an infinite one.
        /// </summary>
        private void Restack()
        {
            if (_restacking) return;
            _restacking = true;
            try
            {
                // Settling takes more than one pass, and the guard is why. Giving a section
                // its width makes its body re-layout, which changes the body's HEIGHT --
                // and the restack that change asks for is the one the guard just swallowed.
                // So the first pass necessarily uses the height the body had at its old
                // width, and the size drawing was clipped by exactly that much. Repeat
                // until nothing moves.
                // Five passes rather than four, because the scrollbar is now part of
                // the settling: telling the host how tall the content is can make the bar
                // appear, which narrows the content, which changes the heights again.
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
            e.Graphics.Clear(_theme.Background);
            TextRenderer.DrawText(e.Graphics, _caption, CaptionFont,
                new Rectangle(MenuGutter, 0,
                              Math.Max(20, ClientSize.Width - MenuGutter * 2),
                              CaptionHeight - 3),
                _hasSelection ? _theme.Text : _theme.Muted,
                TextFormatFlags.EndEllipsis | TextFormatFlags.HorizontalCenter
                | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _poll.Stop(); _poll.Dispose(); } catch { }
                try { _narrow.Stop(); _narrow.Dispose(); } catch { }
                try { _tip.Dispose(); } catch { }
                if (ReferenceEquals(Latest, this)) Latest = null;
                _application = null;
            }
            base.Dispose(disposing);
        }
    }
}
