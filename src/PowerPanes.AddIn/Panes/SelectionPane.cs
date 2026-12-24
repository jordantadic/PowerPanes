using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PowerPanes.AddIn.Interop;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// The Selection pane: every shape on the slide, groups opened up, with the lock and
    /// visibility columns and the things PowerPoint's own pane will not do -- shift-select a
    /// run, hide or lock a whole selection at once, and open or close every group.
    ///
    /// THREE LIMITS ARE THE PLATFORM'S, NOT THIS PANE'S, and each is handled rather than
    /// hidden:
    ///
    /// 1. A hidden shape CANNOT be selected. PowerPoint answers "Requested shapes are locked
    ///    for selection". So clicking a hidden row SHOWS it first -- the owner's call -- and
    ///    the tooltip says so before the click.
    /// 2. A shape cannot be moved into or out of a group. Grouping a group with a shape
    ///    flattens it, through every route including the ribbon's own command, which also
    ///    loses the group's name and its animations. Dragging therefore reorders a row
    ///    among its OWN siblings and refuses anything else.
    /// 3. Office will not lend its shape icons: CommandBars.GetImageMso answers E_UNEXPECTED
    ///    for every id. The glyphs here are drawn.
    ///
    /// COM-VISIBLE for the same reason as FormatPane: Office builds it from a ProgID.
    /// </summary>
    [ComVisible(true)]
    [Guid("B7E25C84-19FD-4A63-8C50-7E4D3B9A1F62")]
    [ProgId(ProgIdName)]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IHostedPane))]
    public class SelectionPane : UserControl, IHostedPane
    {
        internal const string ProgIdName = "PowerPanes.SelectionPane";

        /// <summary>The most recent instance, as a fallback when ContentControl will not cross COM.</summary>
        internal static SelectionPane Latest;

        /// <summary>
        /// THE CAPTION AND THE TOOLBAR BOTH SCALE, and neither did until 2026-12-01.
        ///
        /// The owner reported icons clipped at the top of this pane twice. The first fix was
        /// the row heights inside LabeledSection, which is where most of this project's
        /// icons live -- and this toolbar is not in a LabeledSection at all. It is two
        /// IconStrips placed by hand inside a band 28px tall, and at 150% the strips are
        /// 33px, so the shape list below simply covered the bottom of them.
        ///
        /// THE TOOLBAR IS NOW MEASURED FROM THE STRIPS rather than written down, which is
        /// the only version that cannot drift: the band is as tall as the taller strip plus
        /// air. A number here would have to be revisited every time a strip's cell size
        /// changed, and nobody would.
        /// </summary>
        private int CaptionHeight { get { return _theme.S(24); } }

        private int ToolbarHeight
        {
            get
            {
                int tallest = Math.Max(_groupButtons == null ? 0 : _groupButtons.Height,
                                       _bulk == null ? 0 : _bulk.Height);
                return Math.Max(_theme.S(28), tallest + _theme.S(7));
            }
        }

        private readonly PaneTheme _theme;
        private readonly ScrollHost _scroll;
        private readonly ShapeList _list;
        private readonly IconStrip _groupButtons;
        private readonly IconStrip _bulk;
        private readonly ToolTip _tip;
        private readonly PaneMenu _panes;
        private readonly FoldStrip _fold;
        private readonly IconMenu _menu;
        private readonly LoudTip _loud;
        private readonly Timer _poll;

        private readonly HashSet<string> _expanded = new HashSet<string>();
        private List<ShapeNode> _roots = new List<ShapeNode>();
        private string _signature = "\0";
        private string _selectionSignature = "\0";
        private string _caption = "No slide";
        private int _selectedCount;

        /// <summary>
        /// Where a shift-click measures from, held as a ZOrderPosition rather than as the
        /// node itself.
        ///
        /// EVERY selection change rebuilds the tree, so a node kept from the previous click
        /// is a DIFFERENT OBJECT from the one with the same name in the list now. Reference
        /// comparison then said the two clicks were in different containers, the shift
        /// branch never ran, and shift-click behaved exactly like an ordinary click --
        /// which looks like the feature was never written. ZOrderPosition is unique across
        /// the slide and survives the rebuild.
        /// </summary>
        private int _anchorZ = -1;

        /// <summary>Whether the bulk buttons BELONG on screen. Control.Visible answers the
        /// EFFECTIVE question -- a child of a hidden parent says false however its own flag
        /// is set -- so comparing against it before the pane is shown never settles.</summary>
        private bool _bulkShown;

        private dynamic _application;
        private bool _writing;

        public SelectionPane()
        {
            _theme = PaneTheme.Current();
            BackColor = _theme.Background;
            Font = new Font("Segoe UI", 9f);
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.UserPaint, true);
            _tip = Tips.New(_theme);

            _groupButtons = new IconStrip(_theme) { ShowsSelection = false };
            _groupButtons.SetItems(_tip,
                Icon.BoxSelect, Tips.Write(Tips.Keyed("PowerSelect", "hold ~ and drag"),
                    "Drag a box on the slide and everything completely inside it is"
                    + " selected -- even when the drag starts on top of a locked shape,"
                    + " which is the case PowerPoint cannot do at all.",
                    "Pressing this arms it for ONE drag and then it puts itself away."
                    + " Escape cancels.",
                    "Holding ~ does the same thing for as long as you hold it, which is"
                    + " quicker once you know it is there. Ctrl at the same time adds to"
                    + " what is already selected.",
                    "Locked and hidden shapes are skipped: a selection holding a locked"
                    + " shape cannot be moved at all."),
                Icon.Eye, Tips.Write("Show all",
                    "Brings every hidden shape on this slide back.",
                    "This is how hidden shapes come back, because they cannot be SELECTED"
                    + " while hidden -- so there is never a selection left to show."));
            _groupButtons.Picked += delegate (IconStrip strip, int index)
            {
                if (index == 0) { ArmBoxSelect(); return; }
                ShowEverything();
            };
            Controls.Add(_groupButtons);

            // THESE APPEAR WITH ONE SHAPE SELECTED, NOT TWO. They used to need a
            // selection of more than one, on the reasoning that a single shape has its own
            // columns right there in the row -- which is true of Hide and Lock and was
            // never true of PowerName, because the list offers no way to prefix a name.
            // The owner, 2026-12-03: "I just realized that I cannot use the PowerName
            // feature on a single object. Can we change that?" Renaming ONE shape for Morph
            // is the common case, not the rare one: the pair being matched sits on two
            // different slides, so it is reached one shape at a time.
            //
            // All three move together rather than PowerName appearing on its own, so the
            // strip does not change width or shuffle its buttons sideways as the selection
            // grows. A button that moves is a button you hunt for.
            _bulk = new IconStrip(_theme) { ShowsSelection = false, Visible = false };
            _bulk.SetItems(_tip,
                Icon.EyeOff, Tips.Write("Hide the selection",
                    "Hides every selected shape at once.",
                    "It only hides. PowerPoint drops a shape from the selection the moment"
                    + " it becomes hidden, so there is nothing left for a second press to"
                    + " show -- use Show all for that."),
                Icon.Locked, Tips.Write("Lock or unlock the selection",
                    "Locks every selected shape against being moved or resized, or unlocks"
                    + " them if they are all locked already."),
                Icon.MorphPrefix, Tips.Write("PowerName",
                    "Puts !! in front of the name of every selected shape -- one shape or"
                    + " a dozen.",
                    "MORPH MATCHES SHAPES BY NAME when the name starts with !!, whatever"
                    + " kind of shape they are. So a square on one slide can morph into a"
                    + " circle on the next, or a picture into a video, as long as both"
                    + " carry the same !! name.",
                    "Anything already prefixed is left alone, so pressing it twice does"
                    + " not give you !!!!."));
            _bulk.Picked += delegate (IconStrip strip, int index)
            {
                if (index == 0) BulkHide();
                else if (index == 1) BulkLocked();
                else BulkMorphPrefix();
            };
            Controls.Add(_bulk);

            _scroll = new ScrollHost(_theme);
            Controls.Add(_scroll);

            // All four panes, on every pane -- see PaneMenu.
            _panes = new PaneMenu(_theme, _tip);
            Controls.Add(_panes);

            _fold = new FoldStrip(_theme, _tip, "Closes every group on the slide.",
                                  "Opens every group, however deeply nested.", ExpandAll);
            Controls.Add(_fold);

            _menu = new IconMenu(_theme);
            _loud = new LoudTip(_theme);

            _list = new ShapeList(_theme);
            _list.Activated += OnActivated;
            _list.VisibleToggled += OnVisibleToggled;
            _list.LockToggled += OnLockToggled;
            _list.ExpandToggled += OnExpandToggled;
            _list.Renamed += OnRenamed;
            _list.Reordered += OnReordered;
            _list.MenuAsked += OnMenuAsked;
            // The list sizes itself to its rows, so the host hears about it from the
            // list rather than being told at every call site that might have changed it.
            _list.SizeChanged += delegate { _scroll.SetContentHeight(_list.Height); };
            _scroll.Content.Controls.Add(_list);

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
                if (!Mouse.Busy("the PowerLayers poll")) RefreshFromSelection();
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
                RefreshFromSelection();
                Log.Write("selection pane attached");
            }
            catch (Exception ex) { Log.Error("SelectionPane.Attach", ex); }
        }

        public void Detach()
        {
            try { _poll.Stop(); _application = null; }
            catch (Exception ex) { Log.Error("SelectionPane.Detach", ex); }
        }

        internal void SetPolling(bool on)
        {
            if (on) _poll.Start(); else _poll.Stop();
        }

        // ---------------- reading ----------------

        public void RefreshFromSelection()
        {
            // Before the early returns: the lamp must go out even when there is no
            // slide to read, or canceling by switching away leaves it lit for ever.
            SyncBoxSelectLamp();

            if (_application == null || _writing) return;

            try
            {
                dynamic window = _application.ActiveWindow;
                dynamic slide = ActiveSlide(window);
                if (slide == null) { ShowNothing("No slide"); return; }

                string signature;
                List<ShapeNode> roots = ShapeTree.Read(slide.Shapes, _expanded, out signature);

                HashSet<int> selected = ReadSelection(window);
                string selectionSignature = Describe(selected);

                if (signature == _signature && selectionSignature == _selectionSignature) return;
                _signature = signature;
                _selectionSignature = selectionSignature;

                _roots = roots;
                List<ShapeNode> rows = ShapeTree.Flatten(roots);
                _selectedCount = 0;
                foreach (ShapeNode node in rows)
                {
                    node.Selected = selected.Contains(node.Z);
                    if (node.Selected) _selectedCount++;
                }

                _list.SetRows(rows);
                SetCaption(rows.Count == 0
                    ? "Nothing on this slide"
                    : _selectedCount > 0
                        ? _selectedCount + (_selectedCount == 1 ? " selected" : " selected")
                            + " of " + rows.Count
                        : rows.Count + (rows.Count == 1 ? " shape" : " shapes"));

                bool showBulk = _selectedCount >= 1;
                if (_bulkShown != showBulk) { _bulkShown = showBulk; _bulk.Visible = showBulk; Arrange(); }
            }
            catch (COMException)
            {
                // PowerPoint refuses the object model while a dialog is up or a show is
                // running. Ordinary, and not worth a log line every 300 milliseconds.
            }
            catch (Exception ex) { Log.Error("SelectionPane.RefreshFromSelection", ex); }
        }

        private void ShowNothing(string caption)
        {
            if (_signature == "\0:none") return;
            _signature = "\0:none";
            _selectionSignature = "\0";
            _roots = new List<ShapeNode>();
            _list.SetRows(new List<ShapeNode>());
            SetCaption(caption);
        }

        private void SetCaption(string caption)
        {
            if (caption == _caption) return;
            _caption = caption;
            Invalidate(new Rectangle(0, 0, Width, CaptionHeight));
        }

        private static dynamic ActiveSlide(dynamic window)
        {
            try { return window.View.Slide; }
            catch { return null; }
        }

        /// <summary>
        /// Which shapes are selected, by ZOrderPosition.
        ///
        /// A selected GROUP CHILD does not appear in ShapeRange: that reports the group, and
        /// the child arrives separately in ChildShapeRange. Reading only ShapeRange
        /// highlights the group row whenever anybody clicks into a group, which is the wrong
        /// row and looks like a bug in the pane.
        /// </summary>
        private static HashSet<int> ReadSelection(dynamic window)
        {
            var found = new HashSet<int>();
            try
            {
                dynamic selection = window.Selection;
                double type;
                if (!Om.TryNumber(delegate { return selection.Type; }, out type)) return found;
                if ((int)type != 2 && (int)type != 3) return found;

                bool hasChildren;
                dynamic range = null;
                if (Om.TryRead(delegate { return (bool)selection.HasChildShapeRange; }, out hasChildren)
                    && hasChildren)
                {
                    try { range = selection.ChildShapeRange; } catch { }
                }
                if (range == null)
                {
                    try { range = selection.ShapeRange; } catch { return found; }
                }

                double count;
                if (!Om.TryNumber(delegate { return range.Count; }, out count)) return found;
                for (int i = 1; i <= (int)count; i++)
                {
                    dynamic shape;
                    try { shape = range[i]; } catch { continue; }
                    double z;
                    if (Om.TryNumber(delegate { return shape.ZOrderPosition; }, out z)) found.Add((int)z);
                }
            }
            catch { }
            return found;
        }

        private static string Describe(HashSet<int> values)
        {
            var sorted = new List<int>(values);
            sorted.Sort();
            return string.Join(",", sorted.ConvertAll(delegate (int v) { return v.ToString(); }).ToArray());
        }

        // ---------------- acting ----------------

        private void Write(string what, Action act)
        {
            try
            {
                _writing = true;
                act();
            }
            catch (Exception ex) { Log.Error(what, ex); }
            finally
            {
                _writing = false;
                _signature = "\0";          // force the next poll to rebuild
                RefreshFromSelection();
            }
        }

        private void OnVisibleToggled(ShapeNode node)
        {
            Write("hiding a shape", delegate { node.Shape.Visible = node.Visible ? 0 : -1; });
        }

        private void OnLockToggled(ShapeNode node)
        {
            Write("locking a shape", delegate { node.Shape.Locked = !node.Locked; });
        }

        private void OnExpandToggled(ShapeNode node)
        {
            if (node.Expanded) _expanded.Remove(node.Path); else _expanded.Add(node.Path);
            _signature = "\0";
            RefreshFromSelection();
        }

        private void OnRenamed(ShapeNode node, string name)
        {
            Write("renaming a shape", delegate { node.Shape.Name = name; });
        }

        private void ExpandAll(bool open)
        {
            if (!open) _expanded.Clear();
            else ShapeTree.EachGroup(_roots, delegate (ShapeNode node) { _expanded.Add(node.Path); });
            _signature = "\0";
            RefreshFromSelection();
        }

        /// <summary>
        /// Puts the Morph prefix on every selected shape's name.
        ///
        /// WHY !! AT ALL. Morph pairs shapes between two slides by looking at them --
        /// same kind, same size, same position -- and gives up when they are different
        /// kinds. A name beginning !! overrides that: two shapes with the same !! name
        /// are morphed into each other whatever they are, so a square becomes a circle
        /// and a picture becomes a video. It is the one piece of control PowerPoint
        /// gives over Morph, and it is buried in the Selection pane one rename at a time.
        ///
        /// ALREADY-PREFIXED NAMES ARE LEFT ALONE, so pressing it twice cannot produce
        /// !!!!. That also makes it safe on a mixed selection where some shapes were
        /// done earlier.
        ///
        /// IT DOES NOT MAKE THE NAMES MATCH, and it cannot: which shape should morph
        /// into which is a judgement about the deck, not something to guess. This gets
        /// the prefix on; the names themselves are renamed in the list.
        /// </summary>
        /// <summary>
        /// Hands the next drag to PowerSelect. The button exists so the gesture is
        /// findable at all: a feature you can only reach by holding a key nobody told
        /// you about is a feature most people never have.
        /// </summary>
        private void ArmBoxSelect()
        {
            Canvas.BoxSelect box = Canvas.BoxSelect.Current;
            if (box == null) { Log.Write("PowerSelect: the canvas watcher is not running"); return; }
            if (box.ArmOnce() == null) _groupButtons.ArmedIndex = BoxSelectItem;
        }

        /// <summary>Where PowerSelect sits in the toolbar: first, left of Show all.</summary>
        private const int BoxSelectItem = 0;

        /// <summary>
        /// Keeps the PowerSelect button lit while it is waiting for its drag, and puts
        /// it out again the moment the drag happens or something cancels it.
        ///
        /// POLLED, NOT PUSHED. There is one BoxSelect for the add-in and one of these
        /// panes per document window, so a callback would need a subscription list and a
        /// way to drop it when a window closes. This pane already ticks every 300ms.
        /// </summary>
        private void SyncBoxSelectLamp()
        {
            Canvas.BoxSelect box = Canvas.BoxSelect.Current;
            bool lit = box != null && box.OneShotArmed;
            int wanted = lit ? BoxSelectItem : -1;
            if (_groupButtons.ArmedIndex != wanted) _groupButtons.ArmedIndex = wanted;
        }

        private void BulkMorphPrefix()
        {
            List<ShapeNode> chosen = Selected();
            if (chosen.Count == 0) return;

            int added = 0, already = 0;
            Write("prefixing the selection for Morph", delegate
            {
                foreach (ShapeNode node in chosen)
                {
                    string name;
                    try { name = (string)node.Shape.Name; }
                    catch { continue; }

                    if (name != null && name.StartsWith(MorphPrefix, StringComparison.Ordinal))
                    {
                        already++;
                        continue;
                    }
                    try { node.Shape.Name = MorphPrefix + name; added++; }
                    catch (Exception ex) { Log.Error("renaming " + name, ex); }
                }
            });

            Log.Write("PowerName: prefixed " + added + " shape(s), "
                      + already + " already had it");
        }

        /// <summary>What Morph looks for. Two characters, and they are not configurable.</summary>
        private const string MorphPrefix = "!!";

        private void BulkHide()
        {
            List<ShapeNode> chosen = Selected();
            if (chosen.Count == 0) return;
            Write("hiding the selection", delegate
            {
                foreach (ShapeNode node in chosen) node.Shape.Visible = 0;
            });
        }

        /// <summary>
        /// Unhides everything on the slide, groups included.
        ///
        /// This is the ONLY way back. Measured: setting Visible to 0 on a selected shape
        /// takes it out of the selection there and then, so the bulk eye can never be a
        /// toggle -- press it twice and the second press has nothing selected to act on.
        /// </summary>
        private void ShowEverything()
        {
            var all = new List<ShapeNode>();
            Collect(_roots, all);
            Write("showing every shape", delegate
            {
                foreach (ShapeNode node in all) if (!node.Visible) node.Shape.Visible = -1;
            });
        }

        private static void Collect(List<ShapeNode> nodes, List<ShapeNode> into)
        {
            foreach (ShapeNode node in nodes)
            {
                into.Add(node);
                Collect(node.Children, into);
            }
        }

        private void BulkLocked()
        {
            List<ShapeNode> chosen = Selected();
            if (chosen.Count == 0) return;
            bool anyUnlocked = chosen.Exists(delegate (ShapeNode n) { return !n.Locked; });
            Write("locking the selection", delegate
            {
                foreach (ShapeNode node in chosen) node.Shape.Locked = anyUnlocked;
            });
        }

        private List<ShapeNode> Selected()
        {
            return _list.Rows.FindAll(delegate (ShapeNode n) { return n.Selected; });
        }

        /// <summary>
        /// A click on a row, with whatever was being held down.
        ///
        /// Shift and Ctrl are both limited to ONE container, because PowerPoint rejects a
        /// selection that spans a group boundary -- extending onto a group child answers
        /// "To select a shape, its view must be active". Rather than fail, a click that
        /// would cross the boundary simply starts a new selection there.
        /// </summary>
        private void OnActivated(ShapeNode node, Keys modifiers)
        {
            _lastClicked = this;
            ShapeNode anchor = Resolve(_anchorZ);
            bool together = anchor != null && SameContainer(anchor, node);
            List<ShapeNode> wanted = null;

            if ((modifiers & Keys.Shift) != 0 && together)
            {
                List<ShapeNode> siblings = node.Siblings;
                int from = siblings.IndexOf(anchor), to = siblings.IndexOf(node);
                if (from >= 0 && to >= 0)
                {
                    wanted = new List<ShapeNode>();
                    for (int i = Math.Min(from, to); i <= Math.Max(from, to); i++) wanted.Add(siblings[i]);
                }
            }
            else if ((modifiers & Keys.Control) != 0 && together)
            {
                wanted = new List<ShapeNode>();
                foreach (ShapeNode other in node.Siblings)
                    if (other.Selected && other != node) wanted.Add(other);
                if (!node.Selected) wanted.Add(node);
            }

            // Anything else -- no modifier, no usable anchor, or a click that would cross a
            // group boundary -- starts a fresh selection here.
            if (wanted == null || wanted.Count == 0) wanted = new List<ShapeNode> { node };
            if ((modifiers & Keys.Shift) == 0) _anchorZ = node.Z;

            SelectNodes(node, wanted);
        }

        // ---------------- grouping ----------------

        /// <summary>
        /// The PowerLayers list that made the current selection, or null once somebody has
        /// clicked anywhere else.
        ///
        /// WHY CTRL+G NEEDS THIS. The owner, 2026-12-24: "after Shift+Selecting from
        /// PowerLayers, you can't click Ctrl+G to add them to a Group." PowerPoint acts on
        /// its shortcuts when its own window has the keyboard, and a click in this list can
        /// leave the keyboard with the pane. So while the last click was here,
        /// <see cref="Canvas.Shortcuts"/> takes the two grouping keys and runs PowerPoint's
        /// own commands for them.
        ///
        /// ERRING TOWARD TAKING THE KEY IS HARMLESS, which is why this follows the click
        /// rather than trying to work out which window has the focus: what runs is the very
        /// command PowerPoint would have run.
        /// </summary>
        private static SelectionPane _lastClicked;

        internal static SelectionPane HoldingGroupKeys
        {
            get
            {
                SelectionPane pane = _lastClicked;
                if (pane == null) return null;
                try
                {
                    if (pane.IsDisposed || !pane.IsHandleCreated || pane._application == null)
                    { _lastClicked = null; return null; }

                    if (Mouse.ButtonDown
                        && !pane.RectangleToScreen(pane.ClientRectangle).Contains(Cursor.Position))
                    { _lastClicked = null; return null; }
                }
                catch { _lastClicked = null; return null; }
                return pane;
            }
        }

        /// <summary>
        /// The right-click menu. It used to do nothing at all, which left no way to group
        /// from this pane by any route. A right-click on a row outside the selection picks
        /// that row first, as every list does.
        /// </summary>
        private void OnMenuAsked(ShapeNode node, Point where)
        {
            if (!node.Selected) OnActivated(node, Keys.None);
            _lastClicked = this;

            List<ShapeNode> chosen = Selected();
            var items = new List<IconMenu.Item>();
            var acts = new List<bool>();                // true to ungroup
            if (chosen.Count > 1)
            {
                items.Add(new IconMenu.Item { Glyph = Icon.ObjGroup, Text = "Group  (Ctrl+G)" });
                acts.Add(false);
            }
            if (chosen.Exists(delegate (ShapeNode n) { return n.IsGroup; }))
            {
                items.Add(new IconMenu.Item { Glyph = Icon.ObjShape, Text = "Ungroup  (Ctrl+Shift+G)" });
                acts.Add(true);
            }
            if (items.Count == 0)
                items.Add(new IconMenu.Item { Header = true, Text = "Select two or more to group them" });

            _menu.Show(_list, new Rectangle(where, Size.Empty), items, -1,
                       delegate (int index) { if (index < acts.Count) Group(acts[index]); });
        }

        /// <summary>
        /// Groups or ungroups what is selected, with PowerPoint's own command, so the
        /// result and the Ctrl+Z are exactly what Ctrl+G on the slide gives.
        ///
        /// The object model is the second try rather than the first. PowerPoint grays some
        /// commands out until their own ribbon tab is in front (see Mso.EffectOptions), so a
        /// command reported as unavailable is not proof that the selection cannot be grouped.
        /// Only when both refuse is it said out loud.
        /// </summary>
        internal void Group(bool ungroup)
        {
            if (_application == null) return;
            string id = ungroup ? Mso.ObjectsUngroup : Mso.ObjectsGroup;
            string what = ungroup ? "ungrouping the selection" : "grouping the selection";

            bool done = Mso.Enabled(_application, id) && Mso.Execute(_application, id);
            if (!done)
            {
                try
                {
                    Edits.NewUndoEntry(_application, what);
                    dynamic range = _application.ActiveWindow.Selection.ShapeRange;
                    if (ungroup) range.Ungroup(); else range.Group();
                    done = true;
                }
                catch (Exception ex) { Log.Write(what + " was refused: " + ex.Message); }
            }

            _signature = "\0";          // the tree has changed shape
            RefreshFromSelection();
            if (done) { Log.Write(what); return; }

            try
            {
                _loud.Say(ungroup
                    ? "PowerPoint would not ungroup this. Select a group first."
                    : "PowerPoint would not group these. It needs at least two shapes, and it"
                      + " refuses placeholders and shapes that are already inside a group.",
                    _fold, 0, _fold.Height + 2, 5000);
            }
            catch (Exception ex) { Log.Error("explaining a refused group", ex); }
        }

        private ShapeNode Resolve(int z)
        {
            if (z < 0) return null;
            foreach (ShapeNode node in _list.Rows) if (node.Z == z) return node;
            return null;
        }

        /// <summary>
        /// Whether two rows can be in one selection. Compared by the PARENT'S position
        /// rather than by object, for the same rebuild reason as the anchor itself.
        /// </summary>
        private static bool SameContainer(ShapeNode a, ShapeNode b)
        {
            if (a.Parent == null || b.Parent == null) return a.Parent == null && b.Parent == null;
            return a.Parent.Z == b.Parent.Z;
        }

        private void SelectNodes(ShapeNode clicked, List<ShapeNode> wanted)
        {
            Write("selecting shapes", delegate
            {
                // PowerPoint refuses to select a hidden shape at all, so showing it is the
                // price of selecting it. The owner chose this over a row that highlights in
                // the pane and does nothing on the slide.
                foreach (ShapeNode node in wanted)
                    if (!node.Visible) node.Shape.Visible = -1;

                if (wanted.Count == 0) return;
                if (wanted.Count == 1) { wanted[0].Shape.Select(true); return; }

                var indices = new object[wanted.Count];
                for (int i = 0; i < wanted.Count; i++) indices[i] = wanted[i].ContainerIndex;
                dynamic range = clicked.Container.Range(indices);
                range.Select(true);
            });
        }

        /// <summary>
        /// Moves a row among its siblings, one z-order step at a time.
        ///
        /// Stepping rather than setting a position outright, because there is no settable
        /// ZOrderPosition -- and because one BringForward really does move a shape past
        /// exactly one sibling even when that sibling is a group occupying several z slots.
        /// Index 0 is the FRONT of the list, so moving UP the list means bringing forward.
        /// </summary>
        /// <summary>
        /// Puts the dragged rows where they were dropped, however many of them there are.
        ///
        /// The work is done as a desired ORDER rather than as a distance to travel: with
        /// one row a step count was enough, but several rows moving at once shift each
        /// other as they go, and counting steps for that is how a reorder ends up almost
        /// right. So the final order is worked out first, then realised from the front
        /// backwards -- every row that is already in place costs nothing, and each one
        /// that is not needs exactly one multi-step BringForward.
        /// </summary>
        private void OnReordered(List<ShapeNode> moving, int boundary)
        {
            if (moving == null || moving.Count == 0) return;
            List<ShapeNode> siblings = moving[0].Siblings;
            if (siblings == null || siblings.Count < 2) return;
            if (boundary < 0 || boundary > siblings.Count) return;

            var rest = new List<ShapeNode>();
            int insertAt = 0;
            for (int i = 0; i < siblings.Count; i++)
            {
                if (moving.Contains(siblings[i])) continue;
                if (i < boundary) insertAt++;
                rest.Add(siblings[i]);
            }

            var wanted = new List<ShapeNode>(rest);
            wanted.InsertRange(Math.Min(insertAt, wanted.Count), moving);

            // Front-most first, so every position left of the one being settled is
            // already correct and the row can only ever need to come FORWARD.
            var order = new List<ShapeNode>(siblings);
            bool moved = false;
            Write("reordering the shapes", delegate
            {
                for (int target = 0; target < wanted.Count; target++)
                {
                    ShapeNode node = wanted[target];
                    int at = order.IndexOf(node);
                    if (at < 0 || at == target) continue;
                    for (int step = 0; step < at - target; step++) node.Shape.ZOrder(2);
                    order.RemoveAt(at);
                    order.Insert(target, node);
                    moved = true;
                }
            });
            if (!moved) Log.Write("selection pane: the drop changed nothing");
        }

        // ---------------- layout and paint ----------------

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            Arrange();
        }

        /// <summary>Not called Layout: Control already has an event by that name, and a
        /// method hiding it is a warning and a trap for anyone reading the call.</summary>
        private void Arrange()
        {
            int width = ClientSize.Width;
            int wide = _theme.S(PaneMenu.Wide), high = _theme.S(PaneMenu.High);
            _panes.SetBounds(width - wide - _theme.S(6), (CaptionHeight - high) / 2, wide, high);
            _fold.Place(_theme, CaptionHeight);
            _groupButtons.Location = new Point(_theme.S(8), CaptionHeight + _theme.S(3));
            _bulk.Location = new Point(Math.Max(_groupButtons.Right + 8, width - _bulk.PreferredLength - 10),
                                       CaptionHeight + _theme.S(3));

            int top = CaptionHeight + ToolbarHeight;
            _scroll.SetBounds(0, top, width, Math.Max(0, ClientSize.Height - top));
            _list.Width = Math.Max(80, _scroll.ContentWidth);
            _scroll.SetContentHeight(_list.Height);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(_theme.Background);
            TextRenderer.DrawText(g, _caption, Font,
                Rectangle.FromLTRB(_fold.Right + _theme.S(6), 0,
                                   Math.Max(_fold.Right + 20, _panes.Left - 4), CaptionHeight),
                _selectedCount > 0 ? _theme.Text : _theme.Muted,
                TextFormatFlags.EndEllipsis | TextFormatFlags.Left
                | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);

            using (var pen = new Pen(_theme.FieldBorder))
                g.DrawLine(pen, 0, CaptionHeight + ToolbarHeight - 1,
                           ClientSize.Width, CaptionHeight + ToolbarHeight - 1);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _poll.Stop(); _poll.Dispose(); } catch { }
                try { _tip.Dispose(); } catch { }
                try { _menu.Dispose(); } catch { }
                try { _loud.Dispose(); } catch { }
                if (ReferenceEquals(_lastClicked, this)) _lastClicked = null;
                if (ReferenceEquals(Latest, this)) Latest = null;
                _application = null;
            }
            base.Dispose(disposing);
        }
    }
}
