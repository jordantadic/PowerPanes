using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using PowerPanes.AddIn.Interop;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// PowerPlay: the whole slide's build, one animation per row, edited where it is shown.
    ///
    /// IT EXISTS BECAUSE A DROP-DOWN TURNED OUT TO BE THE BETTER IDEA. PowerMove's
    /// Animations section deliberately refused to rebuild PowerPoint's Animation Pane, and
    /// that refusal still stands for what that section does -- apply one effect to the shape
    /// in front of you. What changed is the picker built for it on 2026-11-30, which drew
    /// each animation as a number, a color, a direction and a trigger. The owner: "I never
    /// thought we could build a better animation pane, but as soon as I saw your drop-down
    /// list, it's such a better visualization of the stack of operations with all the
    /// editing right at your fingertips."
    ///
    /// NAMED PowerAnimate FOR ONE DAY. The owner renamed it to PowerPlay on 2026-12-01. The
    /// old ProgID is in the installer's retired list so a machine that saw the first build
    /// does not keep a dead class registered.
    ///
    /// THE ANIMATIONS SECTION IS LEFT EXACTLY AS IT IS, also the owner's instruction. The
    /// two are not duplicates: that section is for giving a shape an animation, this pane is
    /// for seeing and reordering what the slide already does. Merging them would make the
    /// common case -- one shape, one effect -- walk a list of forty rows.
    ///
    /// ## What it does that PowerPoint's own pane does not
    ///
    /// 1. EVERY CELL IS THE EDITOR. Clicking the effect icon opens the effects; clicking the
    ///    direction opens the directions; the wheel over a time nudges it by a tenth.
    ///    PowerPoint sends you to the ribbon for the first and a sub-menu of a context menu
    ///    for the second.
    /// 2. NO HORIZONTAL TIMELINE. The owner's verdict on the colored bars is "really
    ///    clunky". The grouping is a line between rows instead -- see
    ///    <see cref="AnimationList"/>.
    /// 3. THE OBJECT NAME IS A COLUMN, not something to work out from the effect label.
    ///
    /// ## What it cannot do, and why
    ///
    /// The owner asked for Play All / Play From / Play Selected. MEASURED 2026-12-01: of
    /// `AnimationPlayAll`, `AnimationPlayFrom` and `AnimationPlaySelected`, **none exists as
    /// an idMso** -- GetEnabledMso rejects all three outright. Only `AnimationPreview` does,
    /// and it plays the whole slide. So there is one Play button and it previews the slide,
    /// which is honest; three buttons where two cannot work would not be.
    ///
    /// COM-VISIBLE like the other three panes: Office builds it from a ProgID through
    /// ICTPFactory.CreateCTP, so it has to be registered as an ActiveX control, which
    /// tools\install.ps1 does by hand.
    /// </summary>
    [ComVisible(true)]
    [Guid("C4A9D7E2-3B16-4F58-9A21-6E8D5C03B7F4")]
    [ProgId(ProgIdName)]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IHostedPane))]
    public class PlayPane : UserControl, IHostedPane
    {
        internal const string ProgIdName = "PowerPanes.PlayPane";

        /// <summary>The most recent instance, for when ContentControl cannot be reached.</summary>
        internal static PlayPane Latest;

        /// <summary>Scaled, like everything else drawn here -- see SelectionPane.</summary>
        private int CaptionHeight { get { return _theme.S(24); } }

        private const int ToolAdd = 0;
        private const int ToolDelete = 1;
        private const int ToolPlay = 2;

        private readonly PaneTheme _theme;
        private readonly ScrollHost _scroll;
        private readonly AnimationList _list;
        private readonly AnimationHeader _header;
        private readonly IconStrip _tools;
        private readonly IconMenu _menu;
        private readonly ToolTip _tip;
        private readonly PaneMenu _panes;
        private readonly Timer _poll;

        private dynamic _application;
        private string _signature = "\0";
        private string _caption = "No slide";
        private bool _writing;

        private int _toolbarHeight;

        public PlayPane()
        {
            _theme = PaneTheme.Current();
            BackColor = _theme.Background;
            Font = new Font("Segoe UI", _theme.Points(9f));
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.UserPaint, true);
            _tip = Tips.New(_theme);
            _menu = new IconMenu(_theme);

            // THE EDIT BUTTON IS GONE (owner, 2026-12-01: "we can ditch the Edit button.
            // It's pointless now that the entire pane is editable"). It opened the effect
            // list for the picked row, which that row's own icon already does -- a second
            // way to do one thing, in the one place where every cell is already the control
            // for itself. The bin takes its place, because Delete needs somewhere visible
            // to live for anyone who does not reach for the keyboard.
            _tools = new IconStrip(_theme) { ShowsSelection = false, Cell = 22 };
            _tools.SetItems(_tip,
                Icon.AnimationAdd, Tips.Write("Add an animation",
                    "Gives every selected shape a Fade on click, DIRECTLY BELOW the"
                    + " animation picked in the list.",
                    "Inserting where you are looking is the point: PowerPoint always"
                    + " appends to the end of the build, so adding a step in the middle"
                    + " means adding it last and then dragging it back.",
                    "With nothing picked it goes on the end. Fade rather than anything"
                    + " cleverer because the row it creates is a STARTING POINT -- the"
                    + " effect, the direction, and the timing are each one click away in"
                    + " the row itself."),
                Icon.Trash, Tips.Write("Delete the picked animations",
                    "Removes every animation picked in the list. The Delete key does the"
                    + " same thing.",
                    "It acts on what is PICKED -- the rows with the bar down the left"
                    + " edge -- and never on the fainter highlight, which only says which"
                    + " animations belong to the shape selected on the slide."),
                Icon.PlayPreview, Tips.Write("Preview the slide",
                    "Plays the whole build, the same as Animations > Preview.",
                    "IT IS ALWAYS THE WHOLE SLIDE. PowerPoint's own Play From and Play"
                    + " Selected are not reachable by an add-in -- measured, the command"
                    + " ids for them do not exist -- so a button offering to play from one"
                    + " row would have to lie about what it was doing."));
            _tools.Picked += delegate (IconStrip strip, int index)
            {
                if (index == ToolAdd) AddAnimation();
                else if (index == ToolDelete) DeletePicked();
                else Preview();
            };
            Controls.Add(_tools);

            _header = new AnimationHeader(_theme);
            Controls.Add(_header);

            _scroll = new ScrollHost(_theme);
            Controls.Add(_scroll);

            // All four panes, on every pane -- see PaneMenu.
            _panes = new PaneMenu(_theme, _tip);
            Controls.Add(_panes);

            _list = new AnimationList(_theme);
            _list.CellClicked += OnCellClicked;
            _list.DeleteRequested += delegate { DeletePicked(); };
            _list.Committed += OnCommitted;
            _list.Reordered += OnReordered;
            _list.RowMenu += OnRowMenu;

            // NOTHING SUBSCRIBES TO PickedChanged, AND THAT IS THE FIX. It used to select
            // the animation's shape on the slide, which moved the keyboard focus off this
            // pane -- so Delete reached PowerPoint and deleted the whole object. See the
            // selection note on AnimationList.
            _scroll.Content.Controls.Add(_list);

            // THE EMPTY SPACE BELOW THE LIST IS NOT THE LIST'S. AnimationList is only as
            // tall as its rows, so a press under the last row lands on the scroll host's
            // content panel and the list never hears about it. Both are wired to the same
            // thing, because from the outside it is one surface.
            _scroll.Content.MouseDown += delegate { _list.ClearPicked(); };
            _scroll.MouseDown += delegate { _list.ClearPicked(); };

            _poll = new Timer { Interval = 300 };
            _poll.Tick += delegate
            {
                // Never while a mouse button is held, and never while one of this pane's own
                // menus is open -- a rebuild under an open dropdown moves the row it was
                // opened from.
                // Whether a task pane is on screen is Office's own answer and has
                // nothing to do with the slide, so it is read even while a mouse button is
                // held. It is what keeps the ribbon's toggles honest -- see PaneMenu.
                if (_panes != null) _panes.Sync();
                if (!Mouse.Busy("the PowerPlay poll") && !_menu.IsOpen) Read();
            };

            Latest = this;
        }

        // ---------------- IHostedPane ----------------

        public void Attach(object application)
        {
            try
            {
                _application = application;
                _poll.Start();
                Read();
                Log.Write("play pane attached");
            }
            catch (Exception ex) { Log.Error("PlayPane.Attach", ex); }
        }

        public void Detach()
        {
            try { _poll.Stop(); _application = null; }
            catch (Exception ex) { Log.Error("PlayPane.Detach", ex); }
        }

        internal void SetPolling(bool on)
        {
            if (on) _poll.Start(); else _poll.Stop();
        }

        public void RefreshFromSelection()
        {
            Read();
        }

        // ---------------- reading ----------------

        private dynamic ActiveSlide()
        {
            try
            {
                dynamic window = _application.ActiveWindow;
                if (window == null) return null;
                return window.View.Slide;
            }
            catch { return null; }
        }

        /// <summary>
        /// Every effect in the slide's main sequence, in order.
        ///
        /// INTERACTIVE SEQUENCES ARE LEFT OUT. They are the trigger groups -- "click on this
        /// shape to play that video" -- and nothing in them has a position in the click
        /// order, which is what every column here describes. The video Pause that PowerPoint
        /// pairs with each film lives there, and the PowerPanes tab has a button for those.
        /// </summary>
        private List<dynamic> Effects(dynamic slide)
        {
            var found = new List<dynamic>();
            try
            {
                dynamic sequence = slide.TimeLine.MainSequence;
                int count = (int)sequence.Count;
                for (int i = 1; i <= count; i++) found.Add(sequence[i]);
            }
            catch (Exception ex) { Log.Write("reading the slide's animations: " + ex.Message); }
            return found;
        }

        private void Read()
        {
            if (_application == null || _writing) return;

            dynamic slide = ActiveSlide();
            if (slide == null) { Show(new List<AnimationList.Row>(), "No slide", 0); return; }

            List<dynamic> effects = Effects(slide);
            var rows = new List<AnimationList.Row>();
            foreach (dynamic effect in effects) rows.Add(Describe(effect));

            string caption = rows.Count == 0
                ? "Nothing on this slide is animated"
                : rows.Count + (rows.Count == 1 ? " animation" : " animations");
            Show(rows, caption, SelectedShapeId());
        }

        /// <summary>
        /// Rebuilds the list only when something a row DRAWS has changed.
        ///
        /// The poll runs three times a second and almost every tick finds nothing moved.
        /// Rebuilding regardless would throw away what the owner had picked and fight any
        /// attempt to use the list. Comparing the effects themselves is not an option --
        /// they are COM objects handed back fresh by every call, so no two reads share a
        /// reference even when nothing has changed.
        /// </summary>
        private void Show(List<AnimationList.Row> rows, string caption, int highlight)
        {
            var signature = new StringBuilder();
            foreach (AnimationList.Row row in rows)
            {
                signature.Append(row.ShapeId).Append('|').Append(row.Shape).Append('|')
                         .Append((int)row.Effect).Append((int)row.Class).Append('|')
                         .Append(row.Direction.HasValue ? (int)row.Direction.Value : -1).Append('|')
                         .Append(row.Trigger).Append('|')
                         .Append(row.Delay).Append('|').Append(row.Duration).Append('\u0001');
            }
            string joined = signature.ToString();

            if (joined != _signature)
            {
                _signature = joined;
                _list.SetRows(rows);
                Arrange();
            }

            _list.HighlightShape = highlight;

            if (_caption != caption)
            {
                _caption = caption;
                Invalidate(new Rectangle(0, 0, Width, CaptionHeight));
            }
        }

        private AnimationList.Row Describe(dynamic effect)
        {
            var row = new AnimationList.Row
            {
                Shape = "?", Start = Icon.StartOnClick, Trigger = Motion.TriggerOnClick
            };

            int id;
            if (Om.TryInt(delegate { return effect.Shape.Id; }, out id)) row.ShapeId = id;
            try { row.Shape = (string)effect.Shape.Name; }
            catch { }

            int type;
            if (!Om.TryInt(delegate { return effect.EffectType; }, out type)) type = -1;

            int exitFlag;
            bool exit = Om.TryInt(delegate { return effect.Exit; }, out exitFlag) && exitFlag != 0;
            row.Class = Motion.ClassOf(type, exit);

            if (row.Class == Motion.EffectClass.Media)
            {
                row.Effect = type == Motion.EffectMediaPlay ? Icon.EffectPlay
                           : type == Motion.EffectMediaPause ? Icon.EffectPause
                           : Icon.EffectStop;
                row.EffectName = type == Motion.EffectMediaPlay ? "Play"
                               : type == Motion.EffectMediaPause ? "Pause" : "Stop";
            }
            else
            {
                int kind = KindOf(type);
                if (kind >= 0)
                {
                    row.Effect = EffectIcons[kind];
                    row.EffectName = exit ? Motion.ExitNames[kind] : Motion.EntranceNames[kind];
                }
                else
                {
                    // ONE GENERIC STAR FOR THE HUNDRED-ODD PRESETS THIS PANE HAS NO DRAWING
                    // FOR, colored by family (owner, 2026-12-01). PowerPoint's own gallery
                    // does the same thing: its stars differ only in color, and the shape
                    // carries no information at all. So the color is the information, and
                    // it is measured rather than guessed -- see Motion.ClassOf.
                    row.Effect = Icon.EffectStar;
                    row.EffectName = "Effect " + type;
                }

                if (kind == Motion.FlyItem || kind == Motion.WipeItem || kind == Motion.FloatItem)
                    row.Direction = DirectionIcon(EdgeOf(effect, kind, type));
            }

            int trigger;
            if (Om.TryInt(delegate { return effect.Timing.TriggerType; }, out trigger))
                row.Trigger = trigger;
            row.Start = row.Trigger == Motion.TriggerWithPrevious ? Icon.StartWith
                      : row.Trigger == Motion.TriggerAfterPrevious ? Icon.StartAfter
                      : Icon.StartOnClick;

            row.Delay = Seconds(effect, false);
            row.Duration = Seconds(effect, true);
            return row;
        }

        private static readonly Icon[] EffectIcons =
        {
            Icon.EffectAppear, Icon.EffectFade, Icon.EffectFly,
            Icon.EffectFloat, Icon.EffectWipe
        };

        private static int KindOf(int type)
        {
            if (type == Motion.EffectFloatUp || type == Motion.EffectFloatDown) return Motion.FloatItem;
            return Array.IndexOf(Motion.EffectIds, type);
        }

        private static Motion.From EdgeOf(dynamic effect, int kind, int type)
        {
            // Float carries its edge in WHICH EFFECT it is -- Float Up and Float Down are
            // two different presets -- so reading Direction for it answers nothing.
            if (kind == Motion.FloatItem)
                return type == Motion.EffectFloatDown ? Motion.From.Top : Motion.From.Bottom;

            int direction;
            return Om.TryInt(delegate { return effect.EffectParameters.Direction; }, out direction)
                   ? Motion.EdgeOfDirection(direction) : Motion.From.Bottom;
        }

        private static Icon DirectionIcon(Motion.From edge)
        {
            switch (edge)
            {
                case Motion.From.Left: return Icon.FromLeft;
                case Motion.From.Top: return Icon.FromTop;
                case Motion.From.Right: return Icon.FromRight;
                default: return Icon.FromBottom;
            }
        }

        /// <summary>
        /// A time, as a short string. NEVER CultureInfo.CurrentCulture: the box this feeds is
        /// parsed back by Units, and a comma decimal separator going out where a full stop is
        /// expected coming in makes every edit on a European machine revert itself.
        /// </summary>
        private static string Seconds(dynamic effect, bool duration)
        {
            float value;
            try { value = duration ? (float)effect.Timing.Duration : (float)effect.Timing.TriggerDelayTime; }
            catch { return "-"; }
            return value.ToString("0.##", CultureInfo.InvariantCulture);
        }

        private int SelectedShapeId()
        {
            try
            {
                dynamic selection = _application.ActiveWindow.Selection;
                int type;
                if (!Om.TryInt(delegate { return selection.Type; }, out type) || type != 2) return 0;
                int id;
                return Om.TryInt(delegate { return selection.ShapeRange[1].Id; }, out id) ? id : 0;
            }
            catch { return 0; }
        }

        // ---------------- editing ----------------

        private void OnCellClicked(AnimationList list, int index, AnimationList.Cell cell,
                                   Rectangle bounds)
        {
            AnimationList.Row row = list.At(index);
            if (row == null) return;

            // Turning a video's Play into a Fade is not an edit anybody means to make, and
            // it would break the slide. The cell is still drawn, so the row reads normally;
            // it simply does not open.
            if (row.Class == Motion.EffectClass.Media) return;

            Rectangle where = bounds;
            Point listOrigin = list.PointToScreen(Point.Empty);
            Point mine = PointToScreen(Point.Empty);
            where.Offset(listOrigin.X - mine.X, listOrigin.Y - mine.Y);

            if (cell == AnimationList.Cell.Effect) ShowEffects(index, row, where);
            else if (cell == AnimationList.Cell.From) ShowDirections(index, row, where);
            else if (cell == AnimationList.Cell.Start) ShowTriggers(index, row, where);
        }

        /// <summary>
        /// Right-clicked a row.
        ///
        /// ONE ITEM, AND IT HANDS OVER TO POWERPOINT. The owner asked for "Effect Options"
        /// to reach "the standard dialog that contains more advanced" settings, and that is
        /// exactly what this does -- it does not reimplement the dialog, which holds sound,
        /// after-animation dimming, text-by-word and repeat.
        /// </summary>
        private void OnRowMenu(AnimationList list, int index, Point at)
        {
            AnimationList.Row row = list.At(index);
            if (row == null) return;

            Point listOrigin = list.PointToScreen(Point.Empty);
            Point mine = PointToScreen(Point.Empty);
            var where = new Rectangle(at.X + listOrigin.X - mine.X,
                                      at.Y + listOrigin.Y - mine.Y, 1, 1);

            var items = new List<IconMenu.Item>
            {
                new IconMenu.Item { Glyph = Icon.EffectStar, Text = "Effect Options..." }
            };
            _menu.Show(this, where, items, -1, delegate { EffectOptions(index); });
        }

        /// <summary>
        /// Opens PowerPoint's own Effect Options dialog for one row.
        ///
        /// ## THREE STEPS, AND NONE OF THEM IS OPTIONAL
        ///
        /// `EffectOptionsDialog` is the real command -- it reports its label as
        /// "More Options...", which is why 28 guesses at an "AnimationEffectOptions"
        /// spelling all came back as no such id. But measured 2026-12-03 it reports
        /// DISABLED under every condition this pane can arrange from outside the ribbon,
        /// including with the animated shape selected on the slide. So does
        /// `AnimationDuration` and `AnimationDelay`, their neighbours in the same group,
        /// which is the tell: these are Animations-TAB controls and PowerPoint gates them
        /// on that tab being the one in front.
        ///
        /// Hence: select the shape, bring the Animations tab forward through the ribbon
        /// object (`IRibbonUI.ActivateTabMso` -- the only way, and only the ribbon has it),
        /// then press the command.
        ///
        /// ## AND IT SAYS SO WHEN IT CANNOT
        ///
        /// PowerPoint may still refuse, and an add-in cannot see the Animation Pane's own
        /// idea of which effect is current -- so on a shape with several effects the dialog
        /// may open on the first of them rather than the row that was right-clicked. Both
        /// of those are reported rather than hidden: a dialog that silently opens on the
        /// wrong animation is worse than a sentence saying which.
        /// </summary>
        private void EffectOptions(int index)
        {
            AnimationList.Row row = _list.At(index);
            if (row == null || _application == null) return;

            // SELECTING THE SHAPE MOVES THE FOCUS OFF THIS PANE, which everywhere else in
            // PowerPlay is a bug -- see the selection note on AnimationList, where it cost
            // the Delete key. Here it is the point: we are handing the row to PowerPoint.
            bool selected = false;
            try
            {
                dynamic slide = ActiveSlide();
                if (slide != null)
                {
                    dynamic shapes = slide.Shapes;
                    int count = Convert.ToInt32(shapes.Count);
                    for (int i = 1; i <= count; i++)
                    {
                        int id;
                        if (!Om.TryInt(delegate { return shapes[i].Id; }, out id)) continue;
                        if (id != row.ShapeId) continue;
                        shapes[i].Select();
                        selected = true;
                        break;
                    }
                }
            }
            catch (Exception ex) { Log.Error("selecting the animated shape", ex); }

            if (!selected)
            {
                Log.Write("Effect Options: no shape on this slide has id " + row.ShapeId);
                return;
            }

            Action<string> activate = Connect.ActivateTab;
            if (activate != null) activate("TabAnimations");

            if (Mso.Execute(_application, Mso.EffectOptions)) return;

            // The fallback is PowerPoint's Animation Pane, where Effect Options is on every
            // entry's own dropdown. It is one more click than the dialog, and it is the
            // place the dialog actually lives.
            Log.Write("Effect Options refused; opening the Animation Pane instead");
            Mso.Execute(_application, Mso.AnimationPane);
            MessageBox.Show(this,
                "PowerPoint would not open Effect Options from here.\r\n\r\n"
                + "Its own Animation Pane is now open -- the dialog is on each entry's"
                + " dropdown, under Effect Options.",
                "PowerPanes - Effect Options", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        /// <summary>
        /// The five effects coming in and the same five going out, in one list.
        ///
        /// ONE MENU RATHER THAN A MENU AND A TOGGLE, because an exit IS the same effect with
        /// a flag -- measured 2026-11-30, identical presetID, presetClass "entr" against
        /// "exit". Putting them in one list is the truthful arrangement and it is also the
        /// quicker one: changing Fade In to Fade Out is one click here and two controls in
        /// PowerMove.
        /// </summary>
        private void ShowEffects(int index, AnimationList.Row row, Rectangle where)
        {
            var items = new List<IconMenu.Item>();
            for (int pass = 0; pass < 2; pass++)
            {
                bool exit = pass == 1;
                for (int i = 0; i < Motion.EffectIds.Length; i++)
                    items.Add(new IconMenu.Item
                    {
                        Glyph = EffectIcons[i],
                        Tint = exit ? _theme.Exit : _theme.Entrance,
                        Text = exit ? Motion.ExitNames[i] : Motion.EntranceNames[i]
                    });
            }

            int current = Array.IndexOf(EffectIcons, row.Effect);
            int selected = current < 0 ? -1
                         : current + (row.Class == Motion.EffectClass.Exit
                                      ? Motion.EffectIds.Length : 0);

            _menu.Show(this, where, items, selected, delegate (int choice)
            {
                bool exit = choice >= Motion.EffectIds.Length;
                int item = exit ? choice - Motion.EffectIds.Length : choice;
                SetEffect(index, item, exit);
            });
        }

        private void ShowDirections(int index, AnimationList.Row row, Rectangle where)
        {
            if (!row.Direction.HasValue) return;      // Appear and Fade have no direction

            var items = new List<IconMenu.Item>
            {
                new IconMenu.Item { Glyph = Icon.FromLeft, Text = "From the left" },
                new IconMenu.Item { Glyph = Icon.FromTop, Text = "From the top" },
                new IconMenu.Item { Glyph = Icon.FromRight, Text = "From the right" },
                new IconMenu.Item { Glyph = Icon.FromBottom, Text = "From the bottom" }
            };
            int selected = row.Direction == Icon.FromLeft ? 0
                         : row.Direction == Icon.FromTop ? 1
                         : row.Direction == Icon.FromRight ? 2 : 3;

            _menu.Show(this, where, items, selected, delegate (int choice)
            {
                SetDirection(index, (Motion.From)choice);
            });
        }

        private void ShowTriggers(int index, AnimationList.Row row, Rectangle where)
        {
            var items = new List<IconMenu.Item>
            {
                new IconMenu.Item { Glyph = Icon.StartOnClick, Text = "On click" },
                new IconMenu.Item { Glyph = Icon.StartWith, Text = "With previous" },
                new IconMenu.Item { Glyph = Icon.StartAfter, Text = "After previous" }
            };
            _menu.Show(this, where, items, row.Trigger - 1, delegate (int choice)
            {
                SetTrigger(index, choice + 1);
            });
        }

        /// <summary>
        /// Runs something against one effect, by INDEX, re-reading the sequence first.
        ///
        /// THE COM OBJECT IS NEVER HELD ACROSS A CLICK. Every read hands back a fresh
        /// wrapper, and the thing the owner clicked a moment ago may have been deleted or
        /// reordered since -- by an undo, or by PowerPoint's own Animation Pane. Looking it
        /// up again by position is the only way to be sure the write lands where the row
        /// said it would.
        /// </summary>
        private void With(int index, string what, Action<dynamic> action)
        {
            With(Spread(index), what, action);
        }

        /// <summary>
        /// WHICH ROWS AN EDIT ACTUALLY LANDS ON -- every picked row when the edited one is
        /// among them, otherwise just the edited one.
        ///
        /// This is the owner's bulk edit (2026-12-01), and it is the version he said he
        /// would prefer if the other turned out awkward: "editing one of the 5 durations
        /// should apply that same change to all 5. If that's easier, that's totally
        /// acceptable and intuitive." It IS easier, and it is also better -- a separate row
        /// of bulk fields at the top of the pane would be a second set of controls that
        /// look like the real ones, do something subtly different, and have to be kept in
        /// step with them for ever. This way there is one control per column and the
        /// selection decides its reach, which is the rule the rest of Windows already uses.
        ///
        /// It covers every editable column, not only the times: changing the effect, the
        /// direction or the trigger on one of five picked rows changes all five.
        /// </summary>
        private List<int> Spread(int index)
        {
            List<int> picked = _list.PickedRows;
            if (picked.Count > 1 && picked.Contains(index)) return picked;
            return new List<int> { index };
        }

        /// <summary>
        /// Runs something against each of these effects, by INDEX, re-reading the sequence
        /// first.
        ///
        /// THE COM OBJECT IS NEVER HELD ACROSS A CLICK. Every read hands back a fresh
        /// wrapper, and the thing the owner clicked a moment ago may have been deleted or
        /// reordered since -- by an undo, or by PowerPoint's own Animation Pane. Looking it
        /// up again by position is the only way to be sure the write lands where the row
        /// said it would.
        ///
        /// ONE UNDO ENTRY FOR THE WHOLE SET. Changing the duration of five animations is
        /// one thing the owner did and should be one Ctrl+Z, not five. See
        /// <see cref="Edits.NewUndoEntry"/> for why this has to be said out loud at all.
        /// </summary>
        private void With(List<int> indexes, string what, Action<dynamic> action)
        {
            if (_application == null || indexes == null || indexes.Count == 0) return;
            dynamic slide = ActiveSlide();
            if (slide == null) return;

            try
            {
                _writing = true;
                Edits.NewUndoEntry(_application, what);
                List<dynamic> effects = Effects(slide);
                foreach (int index in indexes)
                {
                    if (index < 0 || index >= effects.Count) continue;
                    action(effects[index]);
                }
                _signature = "\0";          // whatever changed, the rows have to be redrawn
            }
            catch (Exception ex) { Log.Error(what, ex); }
            finally { _writing = false; Read(); }
        }

        private void SetEffect(int index, int item, bool exit)
        {
            With(index, "changing an animation effect", delegate (dynamic effect)
            {
                int type = Motion.EffectIds[item];
                if (item == Motion.FloatItem)
                {
                    // Float keeps whichever way it was already going, so changing Fade to
                    // Float does not silently reverse a direction the owner chose.
                    int current;
                    bool down = Om.TryInt(delegate { return effect.EffectType; }, out current)
                                && current == Motion.EffectFloatDown;
                    type = down ? Motion.EffectFloatDown : Motion.EffectFloatUp;
                }

                effect.EffectType = type;
                try { effect.Exit = exit ? Motion.MsoTrue : Motion.MsoFalse; }
                catch (Exception ex) { Log.Write("setting the exit flag: " + ex.Message); }
                Log.Write("an animation is now "
                          + (exit ? Motion.ExitNames[item] : Motion.EntranceNames[item]));
            });
        }

        private void SetDirection(int index, Motion.From edge)
        {
            With(index, "changing an animation direction", delegate (dynamic effect)
            {
                int type;
                int kind = Om.TryInt(delegate { return effect.EffectType; }, out type)
                           ? KindOf(type) : -1;

                if (kind == Motion.FloatItem)
                {
                    effect.EffectType = edge == Motion.From.Top
                                        ? Motion.EffectFloatDown : Motion.EffectFloatUp;
                    return;
                }

                // Setting Direction on an effect that has none RAISES, and swallowing that
                // would leave this pane unable to tell a real failure from a meaningless
                // one. The menu does not offer a direction for those effects at all.
                effect.EffectParameters.Direction = Motion.DirectionFor(edge);
            });
        }

        private void SetTrigger(int index, int trigger)
        {
            With(index, "changing an animation trigger", delegate (dynamic effect)
            {
                // 1, 2 and 3 are the only real trigger types -- measured; 6 through 10 are
                // accepted and silently become 1 -- so nothing else is ever written.
                effect.Timing.TriggerType = trigger;
            });
        }

        private void OnCommitted(AnimationList list, int index, AnimationList.Cell cell, string text)
        {
            double seconds;
            if (!Units.TryParsePlain(text, out seconds) || seconds < 0)
            {
                // A typo reverts rather than writing something arbitrary. The next poll
                // redraws the box with what the effect actually says.
                _signature = "\0";
                Read();
                return;
            }

            With(index, "changing an animation time", delegate (dynamic effect)
            {
                if (cell == AnimationList.Cell.Duration) effect.Timing.Duration = (float)seconds;
                else effect.Timing.TriggerDelayTime = (float)seconds;
            });
        }

        /// <summary>
        /// Moves the dragged animations to a new place in the build, as a block.
        ///
        /// MoveTo IS 1-BASED AND THE LIST IS 0-BASED, which is half the arithmetic and all
        /// of the risk: an off-by-one here does not fail, it silently reorders somebody's
        /// build by one step.
        ///
        /// THE OTHER HALF IS THAT EVERY MOVE RENUMBERS WHAT IS LEFT. Moving row 2 to the end
        /// makes the old row 5 into row 4, so the second source in the list is no longer
        /// where it was when the drag started. The positions are therefore SIMULATED in an
        /// ordinary list first, and each real move is issued against a freshly read
        /// sequence -- a COM wrapper taken before a move is not something to trust, since an
        /// Effect is bound to its place in the sequence rather than to itself.
        ///
        /// "to" is a BOUNDARY in the original numbering: 0 is above the first row, Count is
        /// below the last. Subtracting the sources that were already above it turns that
        /// into the position the block starts at once they have been lifted out.
        /// </summary>
        private void OnReordered(AnimationList list, List<int> sources, int to)
        {
            if (_application == null || sources == null || sources.Count == 0) return;
            dynamic slide = ActiveSlide();
            if (slide == null) return;

            int before = 0;
            foreach (int s in sources) if (s < to) before++;
            int start = to - before;

            try
            {
                _writing = true;
                Edits.NewUndoEntry(_application, "reordering animations");

                int count = Effects(slide).Count;
                var order = new List<int>();
                for (int i = 0; i < count; i++) order.Add(i);

                for (int i = 0; i < sources.Count; i++)
                {
                    int now = order.IndexOf(sources[i]);
                    int target = start + i;
                    if (now < 0 || now == target) continue;

                    List<dynamic> live = Effects(slide);
                    if (now >= live.Count || target >= live.Count) continue;
                    live[now].MoveTo(target + 1);

                    order.RemoveAt(now);
                    order.Insert(target, sources[i]);
                }

                Log.Write("moved " + sources.Count + " animation(s) to position " + (start + 1));
                _signature = "\0";
            }
            catch (Exception ex) { Log.Error("reordering animations", ex); }
            finally { _writing = false; Read(); }

            // The block keeps its selection where it landed, so a second drag carries the
            // same animations rather than whatever is now sitting under the pointer.
            _list.PickRange(start, sources.Count);
        }

        // ---------------- the toolbar ----------------

        /// <summary>
        /// Adds a Fade to every selected shape, DIRECTLY BELOW the picked animation.
        ///
        /// THE POSITION IS THE POINT (owner, 2026-12-01): "Add should insert an animation
        /// directly below the currently selected animation. That way you can insert it
        /// exactly where you want it to be located." PowerPoint always appends, so adding a
        /// step in the middle of a build means adding it last and dragging it back -- and
        /// before today this pane could not drag either.
        ///
        /// `AddEffect` takes an Index, 1-based, and -1 means append. With nothing picked it
        /// appends, which is the honest answer to "below what?".
        /// </summary>
        private void AddAnimation()
        {
            if (_application == null) return;
            dynamic slide = ActiveSlide();
            if (slide == null) return;

            List<int> picked = _list.PickedRows;
            int at = picked.Count > 0 ? picked[picked.Count - 1] + 2 : -1;

            try
            {
                _writing = true;
                Edits.NewUndoEntry(_application, "adding an animation");
                dynamic selection = _application.ActiveWindow.Selection;
                int type;
                if (!Om.TryInt(delegate { return selection.Type; }, out type) || type != 2)
                {
                    Log.Write("add animation: nothing is selected");
                    return;
                }

                dynamic range = selection.ShapeRange;
                int count;
                if (!Om.TryInt(delegate { return range.Count; }, out count)) return;

                dynamic sequence = slide.TimeLine.MainSequence;
                for (int i = 1; i <= count; i++)
                {
                    sequence.AddEffect(range[i], Motion.EffectFade, 0, Motion.TriggerOnClick, at);

                    // Each one goes below the last, so two selected shapes keep the order
                    // they were selected in rather than ending up reversed.
                    if (at > 0) at++;
                }

                Log.Write("added a Fade to " + count + " shape(s) at position "
                          + (at < 0 ? "the end" : (at - count).ToString()));
                _signature = "\0";
            }
            catch (Exception ex) { Log.Error("adding an animation", ex); }
            finally { _writing = false; Read(); }
        }

        /// <summary>
        /// DESCENDING, ALWAYS. Deleting animation 2 of 5 makes the old 3 into the new 2, so a
        /// forward loop over picked indexes deletes the wrong effects from the second one
        /// onwards -- and every one of them is somebody's slide.
        /// </summary>
        private void DeletePicked()
        {
            List<int> picked = _list.PickedRows;
            if (picked.Count == 0) return;

            dynamic slide = ActiveSlide();
            if (slide == null) return;

            try
            {
                _writing = true;
                Edits.NewUndoEntry(_application, "deleting animations");
                List<dynamic> effects = Effects(slide);
                int removed = 0;
                for (int i = picked.Count - 1; i >= 0; i--)
                {
                    int index = picked[i];
                    if (index < 0 || index >= effects.Count) continue;
                    try { effects[index].Delete(); removed++; }
                    catch (Exception ex) { Log.Write("could not delete an animation: " + ex.Message); }
                }
                Log.Write("deleted " + removed + " animation(s) of " + effects.Count);
                _signature = "\0";
                _list.ClearPicked();
            }
            catch (Exception ex) { Log.Error("deleting animations", ex); }
            finally { _writing = false; Read(); }
        }

        private void Preview()
        {
            if (_application == null) return;
            if (!Mso.Execute(_application, Mso.AnimationPreview))
                Log.Write("preview: PowerPoint would not run AnimationPreview");
        }

        // ---------------- layout ----------------

        protected override void OnLayout(LayoutEventArgs e)
        {
            base.OnLayout(e);
            Arrange();
        }

        /// <summary>
        /// THE NULL GUARD IS NOT DEFENSIVE PADDING, it is required. Setting Font in the
        /// constructor raises OnFontChanged, which performs a layout, which arrives here
        /// before a single child control has been created. Caught by the preview harness;
        /// through PowerPoint it would have arrived as a bare NullReferenceException out of
        /// CoCreateInstance, naming nothing and looking like a broken build.
        /// </summary>
        private void Arrange()
        {
            if (_tools == null || _header == null || _scroll == null || _list == null) return;

            int width = ClientSize.Width;
            int wide = _theme.S(PaneMenu.Wide), high = _theme.S(PaneMenu.High);
            if (_panes != null)
                _panes.SetBounds(width - wide - _theme.S(6), (CaptionHeight - high) / 2,
                                 wide, high);
            _toolbarHeight = _tools.Height + _theme.S(8);
            _tools.Location = new Point(_theme.S(8), CaptionHeight + _theme.S(3));

            // THE SCROLL AREA IS SIZED FIRST AND THE HEADER TAKES ITS WIDTH FROM THE LIST.
            // The header draws the same columns the rows do, from the same code -- but only
            // if it is the same WIDTH, and the list is narrower than the pane whenever the
            // scrollbar is showing. Sizing the header to the pane instead puts every title
            // about seven pixels right of the column it names.
            int top = CaptionHeight + _toolbarHeight;
            int headerHeight = _header.Height;
            int listTop = top + headerHeight;

            _scroll.SetBounds(0, listTop, width, Math.Max(0, ClientSize.Height - listTop));
            _list.Width = Math.Max(80, _scroll.ContentWidth);
            _scroll.SetContentHeight(_list.Height);
            _header.SetBounds(0, top, _list.Width, headerHeight);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(_theme.Background);
            TextRenderer.DrawText(g, _caption, Font,
                new Rectangle(_theme.S(10), _theme.S(3),
                              Math.Max(20, ClientSize.Width - _theme.S(26 + PaneMenu.Wide)),
                              _theme.S(18)),
                _list != null && _list.Count > 0 ? _theme.Text : _theme.Muted,
                TextFormatFlags.EndEllipsis | TextFormatFlags.Left | TextFormatFlags.NoPrefix);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _poll.Stop(); _poll.Dispose(); } catch { }
                try { _menu.Dispose(); } catch { }
                try { _tip.Dispose(); } catch { }
                if (ReferenceEquals(Latest, this)) Latest = null;
                _application = null;
            }
            base.Dispose(disposing);
        }
    }
}
