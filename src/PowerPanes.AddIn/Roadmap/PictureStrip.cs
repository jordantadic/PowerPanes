using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Windows.Forms;
using PowerPanes.AddIn.Panes;

namespace PowerPanes.AddIn.Roadmap
{
    /// <summary>
    /// The backdrop pictures, in the order they will be used: one row, numbered, dragged to
    /// reorder.
    ///
    /// ## WHY THIS IS DRAWN AND NOT A ListView
    ///
    /// It was a ListView in LargeIcon view, and reordering it did not work for the owner
    /// across four rounds of fixing. The cause, measured at the end: **reordering Items in
    /// an icon view changes the COLLECTION and leaves every icon where it was drawn.**
    /// With four pictures, moving the third left gave a collection reading
    /// `pic1 pic3 pic2 pic4` while pic3 sat at x=291 and pic2 at x=152, exactly where they
    /// had been. `AutoArrange` is true and does not cover it; `ArrangeIcons` does not
    /// either. Nothing appeared to happen because nothing did.
    ///
    /// Worse, every test agreed with me, because every test read `Items` rather than
    /// pixels. His log is what settled it: ten lines saying "moved 1 picture(s) right" for
    /// ten presses he could see no result from.
    ///
    /// So the control is drawn here, where position is a number this code owns. The owner
    /// offered the shape himself -- "if a single-row horizontal list would be the easiest
    /// way to enable reordering, that works too" -- and a single row is also the honest
    /// picture of what the list MEANS: first picture, first section.
    ///
    /// ## What it does
    ///
    /// Click to pick, Ctrl+click to add to the pick. Drag to reorder, with a caret showing
    /// where the drop lands. Delete removes. Ctrl+Left and Ctrl+Right nudge. The wheel
    /// scrolls when there are more pictures than fit.
    /// </summary>
    internal class PictureStrip : Control
    {
        private const int ThumbW = 96;
        private const int ThumbH = 54;
        private const int Gap = 10;
        private const int Pad = 8;
        private const int LabelH = 28;
        private const int DragSlop = 4;

        private class Item
        {
            internal string Path;
            internal Image Thumb;
            internal bool Picked;
        }

        private readonly List<Item> _items = new List<Item>();
        private PaneTheme _theme;

        private int _offset;
        private int _hot = -1;
        private int _pressed = -1;
        private Point _down;
        private bool _dragging;
        private int _caret = -1;

        /// <summary>Raised when the order or the contents change, so the dialog can recount.</summary>
        internal event Action<PictureStrip> Changed;

        internal PictureStrip(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint
                     | ControlStyles.Selectable, true);
            BackColor = theme.FieldBack;
            TabStop = true;
            Height = Pad * 2 + ThumbH + LabelH;
        }

        internal int Count { get { return _items.Count; } }

        internal bool HasPick
        {
            get
            {
                foreach (Item item in _items) if (item.Picked) return true;
                return false;
            }
        }

        internal List<string> Paths
        {
            get
            {
                var paths = new List<string>();
                foreach (Item item in _items) paths.Add(item.Path);
                return paths;
            }
        }

        /// <summary>Adds one picture to the end. The thumbnail is made by the caller.</summary>
        internal void Append(string path, Image thumb)
        {
            if (thumb == null) return;
            _items.Add(new Item { Path = path, Thumb = thumb });
            Raise();
        }

        internal void TakeOut()
        {
            for (int i = _items.Count - 1; i >= 0; i--)
                if (_items[i].Picked)
                {
                    if (_items[i].Thumb != null) _items[i].Thumb.Dispose();
                    _items.RemoveAt(i);
                }
            Raise();
        }

        /// <summary>
        /// Moves every picked picture one place. NOT called Move: `Control.Move` is an
        /// event every control already has, and a method of that name hides it -- which in
        /// this project is now a build error rather than a warning.
        /// </summary>
        internal void Shift(int delta)
        {
            if (delta == 0) return;
            var order = new List<int>();
            for (int i = 0; i < _items.Count; i++) if (_items[i].Picked) order.Add(i);
            if (order.Count == 0) return;
            if (delta < 0 && order[0] == 0) return;
            if (delta > 0 && order[order.Count - 1] == _items.Count - 1) return;
            if (delta > 0) order.Reverse();

            foreach (int at in order)
            {
                Item item = _items[at];
                _items.RemoveAt(at);
                _items.Insert(at + delta, item);
            }
            Raise();
        }

        private void Raise()
        {
            Invalidate();
            var handler = Changed;
            if (handler != null) handler(this);
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            BackColor = theme.FieldBack;
            Invalidate();
        }

        // ------------------------------------------------------------------ geometry

        private int Stride { get { return ThumbW + Gap; } }

        private int FullWidth { get { return Pad * 2 + Math.Max(0, _items.Count * Stride - Gap); } }

        private Rectangle BoxOf(int index)
        {
            int x = Pad + index * Stride - _offset;
            return new Rectangle(x, Pad, ThumbW, ThumbH);
        }

        private int At(Point where)
        {
            for (int i = 0; i < _items.Count; i++)
            {
                Rectangle box = BoxOf(i);
                box.Height += LabelH;
                if (box.Contains(where)) return i;
            }
            return -1;
        }

        /// <summary>
        /// Which GAP a drop at this point lands in -- 0 is before the first picture and
        /// Count is after the last. A boundary rather than an item, because "between these
        /// two" is what a drag means and an item index cannot say "at the end".
        /// </summary>
        private int CaretAt(int x)
        {
            int best = 0;
            for (int i = 0; i <= _items.Count; i++)
            {
                int edge = Pad + i * Stride - Gap / 2 - _offset;
                if (x >= edge) best = i;
            }
            return Math.Max(0, Math.Min(_items.Count, best));
        }

        // ------------------------------------------------------------------ input

        protected override bool IsInputKey(Keys key)
        {
            // Without this the arrow keys go to the dialog's own navigation and never
            // reach OnKeyDown, which is how a keyboard shortcut quietly does nothing.
            if ((key & Keys.KeyCode) == Keys.Left || (key & Keys.KeyCode) == Keys.Right) return true;
            return base.IsInputKey(key);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();
            _down = e.Location;
            _pressed = At(e.Location);
            if (_pressed < 0) { ClearPick(); Invalidate(); return; }

            bool add = (ModifierKeys & Keys.Control) == Keys.Control;
            if (!add && !_items[_pressed].Picked) ClearPick();
            _items[_pressed].Picked = add ? !_items[_pressed].Picked : true;
            Invalidate();
            Raise();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int was = _hot;
            _hot = At(e.Location);
            if (_hot != was) Invalidate();

            if (_pressed < 0 || e.Button != MouseButtons.Left) return;
            if (!_dragging && Math.Abs(e.X - _down.X) + Math.Abs(e.Y - _down.Y) < DragSlop) return;
            _dragging = true;
            int caret = CaretAt(e.X);
            if (caret != _caret) { _caret = caret; Invalidate(); }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_dragging && _pressed >= 0 && _caret >= 0) Drop(_caret);
            _dragging = false;
            _pressed = -1;
            _caret = -1;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hot = -1;
            Invalidate();
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            int over = Math.Max(0, FullWidth - ClientSize.Width);
            if (over == 0) return;
            _offset = Math.Max(0, Math.Min(over, _offset - Math.Sign(e.Delta) * Stride));
            Invalidate();
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.KeyCode == Keys.Delete) { TakeOut(); e.Handled = true; return; }
            if (e.KeyCode == Keys.Left) { Shift(-1); e.Handled = true; return; }
            if (e.KeyCode == Keys.Right) { Shift(1); e.Handled = true; return; }
        }

        /// <summary>
        /// Moves everything picked to a gap. The dragged block is lifted out first and the
        /// target counted down by however many of them were before it, because removing
        /// them shifts the boundary left -- getting that wrong lands the block one place
        /// further right every time, which looks like a drag that almost worked.
        /// </summary>
        private void Drop(int caret)
        {
            var moving = new List<Item>();
            int before = 0;
            for (int i = 0; i < _items.Count; i++)
                if (_items[i].Picked)
                {
                    moving.Add(_items[i]);
                    if (i < caret) before++;
                }
            if (moving.Count == 0) return;

            foreach (Item item in moving) _items.Remove(item);
            int at = Math.Max(0, Math.Min(_items.Count, caret - before));
            _items.InsertRange(at, moving);
            Raise();
        }

        private void ClearPick()
        {
            foreach (Item item in _items) item.Picked = false;
        }

        // ------------------------------------------------------------------ painting

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(_theme.FieldBack);
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;

            using (var label = new Font(Font.FontFamily, 7.5f))
            using (var number = new Font(Font.FontFamily, 8f, FontStyle.Bold))
            using (var ink = new SolidBrush(_theme.Text))
            using (var muted = new SolidBrush(_theme.Muted))
            using (var pickFill = new SolidBrush(Color.FromArgb(70, _theme.Accent)))
            using (var pickEdge = new Pen(_theme.Accent, 2f))
            using (var hotEdge = new Pen(_theme.FieldBorderHot, 1f))
            using (var badge = new SolidBrush(Color.FromArgb(190, 0, 0, 0)))
            {
                for (int i = 0; i < _items.Count; i++)
                {
                    Rectangle box = BoxOf(i);
                    if (box.Right < 0 || box.Left > ClientSize.Width) continue;
                    Item item = _items[i];

                    if (item.Picked) g.FillRectangle(pickFill, Rectangle.Inflate(box, 3, 3));
                    g.DrawImage(item.Thumb, box);
                    if (item.Picked) g.DrawRectangle(pickEdge, box);
                    else if (i == _hot) g.DrawRectangle(hotEdge, box);

                    // THE NUMBER IS THE POINT OF THE CONTROL. The order IS the meaning --
                    // picture one goes with section one -- so it is drawn on the picture
                    // rather than left to be counted.
                    var tag = new Rectangle(box.Left, box.Top, 20, 16);
                    g.FillRectangle(badge, tag);
                    TextRenderer.DrawText(g, (i + 1).ToString(), number, tag, _theme.Text,
                                          TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);

                    var name = new Rectangle(box.Left - Gap / 2, box.Bottom + 3,
                                             ThumbW + Gap, LabelH - 6);
                    TextRenderer.DrawText(g, Path.GetFileNameWithoutExtension(item.Path), label, name,
                                          item.Picked ? _theme.Text : _theme.Muted,
                                          TextFormatFlags.HorizontalCenter | TextFormatFlags.WordBreak
                                          | TextFormatFlags.EndEllipsis);
                }

                if (_dragging && _caret >= 0)
                {
                    int x = Pad + _caret * Stride - Gap / 2 - _offset;
                    using (var caret = new Pen(_theme.Accent, 3f))
                        g.DrawLine(caret, x, Pad - 4, x, Pad + ThumbH + 4);
                }

                if (_items.Count == 0)
                    TextRenderer.DrawText(g, "No pictures yet - press Add pictures",
                                          Font, ClientRectangle, _theme.Muted,
                                          TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                foreach (Item item in _items)
                    if (item.Thumb != null) item.Thumb.Dispose();
            base.Dispose(disposing);
        }
    }
}
