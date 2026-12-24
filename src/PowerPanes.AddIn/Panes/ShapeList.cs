using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// The list of shapes: one owner-drawn row each, with an expander, an icon, the name,
    /// and the lock and visibility columns.
    ///
    /// Owner-drawn rather than a TreeView or a ListView, for the same reason as the rest of
    /// this pane: both of those paint their own chrome from system colors and come out
    /// bright white inside a dark task pane, with no supported way to change it. Drawing
    /// rows is less work than fighting that, and it is what makes the drag indicator and
    /// the two icon columns possible at all.
    /// </summary>
    internal class ShapeList : Control
    {
        /// <summary>
        /// Scaled: each row carries the eye and the padlock, which are buttons, and they
        /// are the smallest click targets in the whole add-in.
        /// </summary>
        private int RowHeight { get { return _theme.S(22); } }
        /// <summary>
        /// ALL FOUR OF THESE SCALE, and three of them did not until 2026-11-30. The row
        /// HEIGHT followed the owner's button scale while the column WIDTHS stayed at their
        /// 100% values, so at 150% every shape glyph was drawn into a 20x31 cell -- a
        /// square drawing squeezed into a tall thin box. The owner spotted it before the
        /// code did: "some squishing of the width of the icons in the PowerLayers pane".
        ///
        /// The lesson is the general one for this scale setting: a size that is NOT put
        /// through the theme is not left alone, it is left BEHIND, and the result is a
        /// distortion rather than an inconsistency. Anything measured in pixels in a drawn
        /// control belongs in Theme.S().
        /// </summary>
        private int Indent { get { return _theme.S(13); } }
        private int ExpanderW { get { return _theme.S(14); } }
        private int IconW { get { return _theme.S(20); } }
        private int ColumnW { get { return _theme.S(22); } }

        private const int DragSlop = 4;

        private PaneTheme _theme;
        private readonly ToolTip _tip;
        private readonly TextBox _editor;
        private List<ShapeNode> _rows = new List<ShapeNode>();

        private int _hot = -1;
        private int _hotPart;             // 1 expander, 2 lock, 3 eye, 0 name
        private ShapeNode _editing;
        private ShapeNode _dragging;
        private List<ShapeNode> _draggingSet;
        private ShapeNode _pendingClick;
        private Point _mouseDown;
        private bool _dragArmed;
        private int _dropIndex = -1;
        private string _shownTip;

        internal event Action<ShapeNode, Keys> Activated;
        internal event Action<ShapeNode> VisibleToggled;
        internal event Action<ShapeNode> LockToggled;
        internal event Action<ShapeNode> ExpandToggled;
        internal event Action<ShapeNode, string> Renamed;

        /// <summary>A row was right-clicked, at this point in the list.</summary>
        internal event Action<ShapeNode, Point> MenuAsked;
        /// <summary>
        /// A drag has finished. The list is every row that moved, in the order they sit
        /// now, and the int is the boundary among the ORIGINAL siblings they were dropped
        /// at -- 0 for the front, Count for the back.
        /// </summary>
        internal event Action<List<ShapeNode>, int> Reordered;

        internal ShapeList(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = theme.Background;
            Font = new Font("Segoe UI", theme.Points(9f));
            _tip = Tips.New(_theme);

            _editor = new TextBox
            {
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = theme.FieldBack,
                ForeColor = theme.Text,
                Visible = false
            };
            _editor.KeyDown += OnEditorKey;
            _editor.LostFocus += delegate { CommitRename(); };
            Controls.Add(_editor);
        }

        internal List<ShapeNode> Rows { get { return _rows; } }

        internal void SetRows(List<ShapeNode> rows)
        {
            _rows = rows ?? new List<ShapeNode>();
            int wanted = Math.Max(1, _rows.Count * RowHeight);
            if (Height != wanted) Height = wanted;
            if (_hot >= _rows.Count) _hot = -1;
            Invalidate();
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            BackColor = theme.Background;
            Invalidate();
        }

        // ---------------- hit testing ----------------

        private Rectangle RowRect(int index)
        {
            return new Rectangle(0, index * RowHeight, Math.Max(1, Width), RowHeight);
        }

        private Rectangle EyeRect(int index)
        {
            return new Rectangle(Width - ColumnW - 4, index * RowHeight, ColumnW, RowHeight);
        }

        private Rectangle LockRect(int index)
        {
            return new Rectangle(Width - 2 * ColumnW - 6, index * RowHeight, ColumnW, RowHeight);
        }

        private Rectangle ExpanderRect(int index)
        {
            return new Rectangle(4 + _rows[index].Depth * Indent, index * RowHeight, ExpanderW, RowHeight);
        }

        private Rectangle NameRect(int index)
        {
            int left = 4 + _rows[index].Depth * Indent + ExpanderW + IconW;
            return Rectangle.FromLTRB(left, index * RowHeight, LockRect(index).Left - 4, (index + 1) * RowHeight);
        }

        private int RowAt(int y)
        {
            int index = y / RowHeight;
            return index >= 0 && index < _rows.Count ? index : -1;
        }

        private int PartAt(int index, Point where)
        {
            if (EyeRect(index).Contains(where)) return 3;
            if (LockRect(index).Contains(where)) return 2;
            if (_rows[index].IsGroup && ExpanderRect(index).Contains(where)) return 1;
            return 0;
        }

        // ---------------- mouse ----------------

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);

            if (_dragArmed && _dragging == null
                && Math.Abs(e.Y - _mouseDown.Y) > DragSlop) StartDrag();

            if (_dragging != null)
            {
                int drop = DropIndexAt(_dragging, e.Y);
                if (drop != _dropIndex) { _dropIndex = drop; Invalidate(); }
                return;
            }

            int row = RowAt(e.Y);
            int part = row >= 0 ? PartAt(row, e.Location) : 0;
            if (row != _hot || part != _hotPart)
            {
                _hot = row;
                _hotPart = part;
                Cursor = row >= 0 ? Cursors.Hand : Cursors.Default;
                ShowTip(row, part);
                Invalidate();
            }
        }

        private void ShowTip(int row, int part)
        {
            string tip = null;
            if (row >= 0)
            {
                ShapeNode node = _rows[row];
                if (part == 3)
                    tip = node.Visible
                        ? Tips.Write("Hide", "Takes this shape off the slide without deleting it.")
                        : Tips.Write("Show", "Puts this shape back on the slide.");
                else if (part == 2)
                    tip = node.Locked
                        ? Tips.Write("Unlock", "Lets this shape be moved and changed again.")
                        : Tips.Write("Lock",
                            "Stops this shape being moved or resized. It can still be"
                            + " selected -- locking blocks the EDIT, not the click.");
                else if (part == 1)
                    tip = Tips.Write(node.Expanded ? "Collapse" : "Expand", "Shows or hides what is inside this group.");
                else if (!node.Visible)
                    tip = Tips.Write(node.Name,
                        "HIDDEN. Clicking shows it first: PowerPoint refuses to select a"
                        + " hidden shape at all. Use the eye to hide it again.");
                else
                    tip = Tips.Write(node.Name,
                        "Click to select it. Shift extends the selection, Ctrl adds one"
                        + " shape, and a double-click renames it.",
                        "Ctrl+G or a right-click groups what is selected.");
            }
            if (tip == _shownTip) return;
            _shownTip = tip;
            _tip.SetToolTip(this, tip ?? string.Empty);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (_hot == -1) return;
            _hot = -1;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            CommitRename();
            if (e.Button == MouseButtons.Right)
            {
                int asked = RowAt(e.Y);
                var menu = MenuAsked;
                if (asked >= 0 && menu != null) menu(_rows[asked], e.Location);
                return;
            }
            if (e.Button != MouseButtons.Left) return;

            int row = RowAt(e.Y);
            if (row < 0) return;
            ShapeNode node = _rows[row];
            int part = PartAt(row, e.Location);

            if (part == 3) { Raise(VisibleToggled, node); return; }
            if (part == 2) { Raise(LockToggled, node); return; }
            if (part == 1) { Raise(ExpandToggled, node); return; }

            _mouseDown = e.Location;
            _dragArmed = true;

            // A PLAIN CLICK ON AN ALREADY-SELECTED ROW IS HELD until the button comes up.
            // Selecting on the way down is right for a single row and fatal for several:
            // it collapses the selection to the one under the pointer, so by the time the
            // drag starts there is only ever one row to move. Held, the drag sees the
            // whole selection, and a click that turns out not to be a drag still
            // collapses it on release -- which is how a file list behaves.
            if (node.Selected && Control.ModifierKeys == Keys.None && SelectedRows().Count > 1)
            {
                _pendingClick = node;
                return;
            }

            _pendingClick = null;
            var activated = Activated;
            if (activated != null) activated(node, Control.ModifierKeys);
        }

        private List<ShapeNode> SelectedRows()
        {
            var found = new List<ShapeNode>();
            foreach (ShapeNode node in _rows) if (node.Selected) found.Add(node);
            return found;
        }

        private void StartDrag()
        {
            int row = RowAt(_mouseDown.Y);
            if (row < 0) { _dragArmed = false; return; }
            _dragging = _rows[row];
            _pendingClick = null;

            // Everything selected that shares this row's parent travels with it. Anything
            // selected inside a different group does not: a shape cannot cross from one
            // container to another (see DropIndexAt), so carrying it along would mean
            // either dropping it silently or failing the whole drag.
            _draggingSet = new List<ShapeNode>();
            List<ShapeNode> siblings = _dragging.Siblings;
            if (siblings != null)
                foreach (ShapeNode node in siblings)
                    if (node.Selected || node == _dragging) _draggingSet.Add(node);
            if (_draggingSet.Count == 0) _draggingSet.Add(_dragging);

            _dropIndex = -1;
            Cursor = Cursors.SizeNS;
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            _dragArmed = false;

            if (_dragging == null)
            {
                // A held click that never became a drag. Now it means what a click means.
                ShapeNode pending = _pendingClick;
                _pendingClick = null;
                if (pending != null)
                {
                    var click = Activated;
                    if (click != null) click(pending, Control.ModifierKeys);
                }
                return;
            }

            List<ShapeNode> moved = _draggingSet;
            int drop = _dropIndex;
            _dragging = null;
            _draggingSet = null;
            _dropIndex = -1;
            Cursor = Cursors.Default;
            Invalidate();

            if (drop < 0 || moved == null || moved.Count == 0) return;

            // Dropping a single row on either side of where it already is changes nothing.
            // With several, the block can still be reshuffled by a drop inside its own
            // span, so only the one-row case can be dismissed this cheaply.
            if (moved.Count == 1)
            {
                int from = moved[0].Siblings.IndexOf(moved[0]);
                if (drop == from || drop == from + 1) return;
            }

            var reordered = Reordered;
            if (reordered != null) reordered(moved, drop);
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            int row = RowAt(e.Y);
            if (row < 0 || PartAt(row, e.Location) != 0) return;
            BeginRename(row);
        }

        /// <summary>
        /// The boundary, in sibling terms, nearest the pointer.
        ///
        /// Only the dragged row's OWN siblings are offered, because moving a shape into or
        /// out of a group is not possible: measured on 2026-11-26, grouping a group with a
        /// shape FLATTENS it -- through Shapes.Range, through Selection.ShapeRange and
        /// through the ribbon's own Group command, which also loses the group's name and
        /// its animations. So the list refuses the drop rather than silently destroying a
        /// group to honor it.
        /// </summary>
        private int DropIndexAt(ShapeNode dragged, int y)
        {
            List<ShapeNode> siblings = dragged.Siblings;
            if (siblings == null || siblings.Count < 2) return -1;

            int best = -1, bestDistance = int.MaxValue;
            for (int i = 0; i <= siblings.Count; i++)
            {
                int boundary = BoundaryY(siblings, i);
                int distance = Math.Abs(boundary - y);
                if (distance < bestDistance) { bestDistance = distance; best = i; }
            }
            // Well outside the band this row belongs to, the answer is "nowhere".
            return bestDistance > 6 * RowHeight ? -1 : best;
        }

        private int BoundaryY(List<ShapeNode> siblings, int index)
        {
            if (index < siblings.Count)
            {
                int row = _rows.IndexOf(siblings[index]);
                return row < 0 ? 0 : row * RowHeight;
            }

            ShapeNode last = siblings[siblings.Count - 1];
            int lastRow = _rows.IndexOf(last);
            if (lastRow < 0) return _rows.Count * RowHeight;
            int end = lastRow;
            while (end + 1 < _rows.Count && _rows[end + 1].Depth > last.Depth) end++;
            return (end + 1) * RowHeight;
        }

        // ---------------- renaming ----------------

        internal void BeginRename(int row)
        {
            if (row < 0 || row >= _rows.Count) return;
            _editing = _rows[row];
            Rectangle where = NameRect(row);
            _editor.SetBounds(where.Left, where.Top + 1, Math.Max(40, where.Width), RowHeight - 3);
            _editor.Text = _editing.Name;
            _editor.Visible = true;
            _editor.Focus();
            _editor.SelectAll();
        }

        private void OnEditorKey(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; CommitRename(); }
            else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; _editing = null; _editor.Visible = false; }
        }

        private void CommitRename()
        {
            if (_editing == null) return;
            ShapeNode node = _editing;
            _editing = null;
            _editor.Visible = false;

            string wanted = _editor.Text.Trim();
            if (wanted.Length == 0 || wanted == node.Name) return;
            var renamed = Renamed;
            if (renamed != null) renamed(node, wanted);
        }

        private static void Raise(Action<ShapeNode> handler, ShapeNode node)
        {
            if (handler != null) handler(node);
        }

        // ---------------- painting ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(_theme.Background);

            for (int i = 0; i < _rows.Count; i++) PaintRow(g, i);

            if (_dragging != null && _dropIndex >= 0)
            {
                int y = BoundaryY(_dragging.Siblings, _dropIndex);
                int left = 4 + _dragging.Depth * Indent;
                using (var pen = new Pen(_theme.Accent, 2f))
                    g.DrawLine(pen, left, y, Width - 8, y);
                using (var brush = new SolidBrush(_theme.Accent))
                    g.FillEllipse(brush, left - 3, y - 3, 6, 6);
            }
        }

        private void PaintRow(Graphics g, int index)
        {
            ShapeNode node = _rows[index];
            Rectangle row = RowRect(index);
            bool hot = index == _hot;

            if (node.Selected)
                using (var fill = new SolidBrush(GlyphButton.Blend(_theme.Accent, _theme.Background, 0.30f)))
                    g.FillRectangle(fill, row);
            else if (hot)
                using (var fill = new SolidBrush(GlyphButton.Blend(_theme.Text, _theme.Background, 0.08f)))
                    g.FillRectangle(fill, row);

            // A hidden shape is drawn faded all the way across, so the state reads from the
            // row rather than only from the far-right column.
            Color ink = node.Visible ? _theme.Text : _theme.Muted;
            Color glyphInk = node.Visible ? _theme.Text : _theme.FieldBorder;

            if (node.IsGroup)
            {
                Rectangle chevron = ExpanderRect(index);
                using (var pen = new Pen(_theme.Muted, 1.5f))
                {
                    float cx = chevron.Left + chevron.Width / 2f - 1f;
                    float cy = chevron.Top + chevron.Height / 2f;
                    if (node.Expanded)
                    {
                        g.DrawLine(pen, cx - 3f, cy - 1.5f, cx, cy + 1.5f);
                        g.DrawLine(pen, cx + 3f, cy - 1.5f, cx, cy + 1.5f);
                    }
                    else
                    {
                        g.DrawLine(pen, cx - 1.5f, cy - 3f, cx + 1.5f, cy);
                        g.DrawLine(pen, cx - 1.5f, cy + 3f, cx + 1.5f, cy);
                    }
                }
            }

            var icon = new Rectangle(4 + node.Depth * Indent + ExpanderW, row.Top + 1, IconW, RowHeight - 2);
            Icons.Draw(g, node.Glyph, icon, glyphInk, _theme);

            TextRenderer.DrawText(g, node.Name, Font, NameRect(index), ink,
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left
                | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);

            // The lock column only draws when it has something to say, or when the pointer
            // is on the row. A padlock on every line is noise on a slide where nothing is
            // locked, and this is the column people use least.
            if (node.Locked || (hot && _hotPart == 2))
                Icons.Draw(g, node.Locked ? Icon.Locked : Icon.Unlocked, LockRect(index),
                           node.Locked ? _theme.Text : _theme.Muted, _theme);

            Icons.Draw(g, node.Visible ? Icon.Eye : Icon.EyeOff, EyeRect(index),
                       node.Visible ? (hot ? _theme.Text : _theme.Muted) : _theme.Text, _theme);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { try { _tip.Dispose(); } catch { } }
            base.Dispose(disposing);
        }
    }
}
