using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// One number, sitting on a dimension line.
    ///
    /// Not a NumericUpDown: the spinner chrome is wider than the number it decorates, and
    /// there is no room for it on a drawing. The keyboard does the same job in less space --
    /// the arrow keys nudge, Shift goes fine, Ctrl goes coarse, and the wheel works once the
    /// box has focus. Enter commits, Escape puts back what was there.
    /// </summary>
    internal class DimField : Panel
    {
        private readonly TextBox _box;
        private PaneTheme _theme;
        private string _committed = string.Empty;
        private bool _selectOnMouseUp;

        /// <summary>The ordinary shape of a field: wide enough for 20.01" and one line tall.</summary>
        internal static readonly Size Flat = new Size(58, 21);

        /// <summary>
        /// The same field stood on end -- see <see cref="Vertical"/>.
        ///
        /// NOT 58 TALL, THE MIRROR OF FLAT. The height box sits INSIDE the drawn shape,
        /// and at the narrowest pane the drawn shape is about 57 pixels tall, so a
        /// mirrored box would have touched both of its edges. 50 still holds 20.01" with
        /// room either side, measured at 9pt.
        /// </summary>
        internal static readonly Size OnEnd = new Size(21, 50);

        private bool _vertical;
        private bool _unfolded;
        private Point _pivot;

        /// <summary>Raised when the user has settled on a value: Enter, a nudge, or leaving.</summary>
        internal event Action<DimField> Committed;

        /// <summary>Which color the border takes while the box has focus.</summary>
        internal bool IsSizeDimension;

        /// <summary>Degrees rather than a length, which changes both parsing and nudging.</summary>
        internal bool IsDegrees;

        /// <summary>Points rather than a length. A line weight is in points whatever the
        /// ruler says, so it must not be converted to inches or centimeters.</summary>
        internal bool IsPoints;

        /// <summary>A bare number with no unit, such as a line spacing multiple.</summary>
        internal bool IsPlain;

        /// <summary>
        /// Whether a nudge may take the value below zero. Almost nothing here may -- a
        /// margin of -3pt is a typo -- but character spacing CONDENSES at negative
        /// values, and clamping it at zero would have made half of that setting
        /// unreachable from the wheel while still being typeable.
        /// </summary>
        internal bool AllowNegative;

        /// <summary>One arrow key. Fine is Shift, coarse is Ctrl. All in display units.</summary>
        internal double Step = 1.0;
        internal double StepFine = 0.2;
        internal double StepCoarse = 10.0;

        /// <summary>
        /// Stands the field on end: a tall narrow box with the number written bottom to
        /// top, which unfolds into an ordinary horizontal box while it is being typed in.
        ///
        /// THE OWNER ASKED FOR IT TO SAVE WIDTH (2026-12-04): "Rotate the horizontal width
        /// inputs 90 degrees to save space." A 58px box in the margin beside the shape, and
        /// another lying across the shape, were the two widest things in a 232px drawing.
        ///
        /// IT CANNOT BE A ROTATED TEXT BOX. A Win32 edit control draws itself, through its
        /// own window, and nothing in WinForms turns one on its side -- a transform on the
        /// parent's Graphics never reaches it. So the number is DRAWN rotated while the
        /// field is idle and the real box is hidden; clicking it unfolds the panel to its
        /// ordinary 58x21 about the same center, shows the box and focuses it, and leaving
        /// folds it back. Typing therefore happens in a normal control with a normal caret
        /// and normal selection, which is the part that had to stay ordinary.
        ///
        /// The pivot is the CENTER, so an unfolded field opens symmetrically over the
        /// drawing rather than shoving itself to one side.
        /// </summary>
        internal bool Vertical
        {
            get { return _vertical; }
            set
            {
                if (_vertical == value) return;
                _vertical = value;
                _box.Visible = !value;
                Fold();
            }
        }

        internal DimField(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Size = new Size(58, 21);
            BackColor = theme.FieldBack;

            _box = new TextBox
            {
                BorderStyle = BorderStyle.None,
                TextAlign = HorizontalAlignment.Center,
                BackColor = theme.FieldBack,
                ForeColor = theme.Text,
                Font = new Font("Segoe UI", 9f)
            };
            Controls.Add(_box);

            _box.KeyDown += OnKeyDown;
            _box.Enter += delegate { _selectOnMouseUp = true; _box.SelectAll(); Invalidate(); };
            // Selecting on Enter alone does not survive the click that caused it: the mouse
            // up that follows puts the caret where the pointer was. Measured here by typing
            // 10 into a box reading 20.00" and getting 20.0100". Clicking a number must mean
            // "replace this", the way PowerPoint's own boxes behave.
            _box.MouseUp += delegate
            {
                if (!_selectOnMouseUp) return;
                _selectOnMouseUp = false;
                _box.SelectAll();
            };
            _box.Leave += delegate { _selectOnMouseUp = false; Commit(); Fold(); Invalidate(); };
            _box.MouseWheel += OnWheel;
            // Windows routes the wheel to whatever is under the pointer, so this works on
            // hover without the box ever being clicked. The panel gets its own handler
            // because the pointer can be on the border rather than on the text.
            MouseWheel += OnWheel;

            LayoutBox();
        }

        internal string Value
        {
            get { return _box.Text; }
            set
            {
                // Never overwrite what somebody is in the middle of typing -- the pane polls
                // PowerPoint several times a second, so the box would fight back. Unedited
                // text IS safe to replace, which is what reformats a value to "20.01"" after
                // it has been committed, and what keeps a focused box current otherwise.
                if (_box.Focused && _box.Text != _committed) return;

                string text = value ?? string.Empty;
                if (_box.Text == text) return;
                _box.Text = text;
                _committed = text;
                if (_box.Focused) _box.SelectAll();
                // A folded field DRAWS the text rather than hosting it, so a new value is
                // invisible until the panel repaints.
                if (_vertical) Invalidate();
            }
        }

        internal bool Editing { get { return _box.Focused; } }

        /// <summary>
        /// A tooltip has to go on the TEXT BOX as well as on the panel. The box covers
        /// almost all of the panel, and a tooltip set only on the panel therefore shows
        /// almost nowhere -- which is how the first set of them went unnoticed entirely.
        /// </summary>
        internal void SetTip(ToolTip tips, string text)
        {
            tips.SetToolTip(this, text);
            tips.SetToolTip(_box, text);
        }

        internal void SetEnabled(bool enabled)
        {
            _box.Enabled = enabled;
            _box.ForeColor = enabled ? _theme.Text : _theme.Muted;
            Invalidate();
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            BackColor = theme.FieldBack;
            _box.BackColor = theme.FieldBack;
            _box.ForeColor = _box.Enabled ? theme.Text : theme.Muted;
            Invalidate();
        }

        /// <summary>Puts back the last accepted text, for Escape and for a rejected value.</summary>
        internal void Revert()
        {
            _box.Text = _committed;
            if (_box.Focused) _box.SelectAll();
        }

        internal void MarkCommitted() { _committed = _box.Text; }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutBox();
        }

        private void LayoutBox()
        {
            // Setting Size in the constructor raises OnResize before the box exists.
            if (_box == null) return;
            int h = _box.PreferredHeight;
            _box.SetBounds(4, Math.Max(1, (Height - h) / 2), Math.Max(10, Width - 8), h);
        }

        /// <summary>
        /// Where a vertical field pivots when it unfolds. The section sets this when it
        /// lays the diagram out, because the center is the only thing that stays put.
        /// </summary>
        internal void PivotOn(int cx, int cy)
        {
            _pivot = new Point(cx, cy);
            Fold();
        }

        private void Fold()
        {
            if (!_vertical) return;
            _unfolded = false;
            _box.Visible = false;
            SetBounds(_pivot.X - OnEnd.Width / 2, _pivot.Y - OnEnd.Height / 2,
                      OnEnd.Width, OnEnd.Height);
            Invalidate();
        }

        private void Unfold()
        {
            if (!_vertical || _unfolded) return;
            _unfolded = true;
            SetBounds(_pivot.X - Flat.Width / 2, _pivot.Y - Flat.Height / 2,
                      Flat.Width, Flat.Height);
            _box.Visible = true;
            LayoutBox();
            BringToFront();
            _box.Focus();
            Invalidate();
        }

        /// <summary>
        /// A click anywhere on a folded field starts editing it.
        ///
        /// The text box is hidden while folded, so there is nothing for the mouse to land
        /// on -- the panel itself has to answer. It is also the only way in: a field that
        /// cannot be clicked can only be reached by tabbing, and these sit on a drawing
        /// where nobody tabs.
        /// </summary>
        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (_vertical && !_unfolded && _box.Enabled) Unfold();
        }

        private void OnKeyDown(object sender, KeyEventArgs e)
        {
            switch (e.KeyCode)
            {
                case Keys.Return:
                    Commit();
                    e.Handled = e.SuppressKeyPress = true;
                    break;
                case Keys.Escape:
                    Revert();
                    e.Handled = e.SuppressKeyPress = true;
                    break;
                case Keys.Up:
                    Nudge(+1, e.Shift, e.Control);
                    e.Handled = e.SuppressKeyPress = true;
                    break;
                case Keys.Down:
                    Nudge(-1, e.Shift, e.Control);
                    e.Handled = e.SuppressKeyPress = true;
                    break;
                case Keys.A:
                    // A single-line TextBox does not handle Ctrl+A itself. Everyone expects
                    // it to, and without it there is no keyboard way to replace a value.
                    if (e.Control)
                    {
                        _box.SelectAll();
                        e.Handled = e.SuppressKeyPress = true;
                    }
                    break;
            }
        }

        private void OnWheel(object sender, MouseEventArgs e)
        {
            if (e.Delta == 0) return;
            // ONE notch, ONE step. A single-line text box does not consume the wheel, so
            // the default window procedure hands it to the parent -- and this control
            // listens to both, which made every step exactly double the one asked for.
            // Measured on Columns, where a step of 1 moved it by 2.
            var handled = e as HandledMouseEventArgs;
            if (handled != null) handled.Handled = true;
            Keys mods = Control.ModifierKeys;
            Nudge(e.Delta > 0 ? 1 : -1, (mods & Keys.Shift) != 0, (mods & Keys.Control) != 0);
        }

        private void Nudge(int direction, bool fine, bool coarse)
        {
            double amount = coarse ? StepCoarse : fine ? StepFine : Step;
            double current;

            if (IsDegrees)
            {
                if (!Units.TryParseDegrees(_box.Text, out current)) return;
                _box.Text = Units.FormatDegrees(current + direction * amount);
            }
            else if (IsPoints)
            {
                if (!Units.TryParsePoints(_box.Text, out current)) return;
                _box.Text = Units.FormatPoints(Floor(current + direction * amount));
            }
            else if (IsPlain)
            {
                if (!Units.TryParsePlain(_box.Text, out current)) return;
                _box.Text = Units.FormatPlain(Floor(current + direction * amount));
            }
            else
            {
                if (!Units.TryParse(_box.Text, out current)) return;
                // Step is in display units; the value is in points.
                _box.Text = Units.Format(current + Units.ToPoints(direction * amount));
            }

            _box.SelectAll();
            Commit();
        }

        private double Floor(double value)
        {
            return AllowNegative ? value : Math.Max(0, value);
        }

        private void Commit()
        {
            if (_box.Text == _committed) return;
            var handler = Committed;
            if (handler != null) handler(this);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Color border = _box.Focused
                ? (IsSizeDimension ? _theme.SizeDim : _theme.PositionDim)
                : _theme.FieldBorder;

            using (var fill = new SolidBrush(_theme.FieldBack))
            using (var pen = new Pen(border))
            {
                var r = new Rectangle(0, 0, Width - 1, Height - 1);
                e.Graphics.FillRectangle(fill, r);
                e.Graphics.DrawRectangle(pen, r);
            }

            if (!_vertical || _unfolded) return;

            // DrawString, not TextRenderer: TextRenderer is GDI and ignores the Graphics
            // transform entirely, so the rotation would simply not happen and the text
            // would land horizontally in a 21px box, clipped to about three characters.
            e.Graphics.TextRenderingHint =
                System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            GraphicsState saved = e.Graphics.Save();
            try
            {
                e.Graphics.TranslateTransform(Width / 2f, Height / 2f);
                e.Graphics.RotateTransform(-90f);      // reads bottom to top, as a ruler does
                using (var ink = new SolidBrush(_box.Enabled ? _theme.Text : _theme.Muted))
                using (var middle = new StringFormat
                       {
                           Alignment = StringAlignment.Center,
                           LineAlignment = StringAlignment.Center,
                           FormatFlags = StringFormatFlags.NoWrap
                       })
                    e.Graphics.DrawString(_box.Text, _box.Font, ink,
                                          new RectangleF(-Height / 2f, -Width / 2f,
                                                         Height, Width), middle);
            }
            finally { e.Graphics.Restore(saved); }
        }
    }
}
