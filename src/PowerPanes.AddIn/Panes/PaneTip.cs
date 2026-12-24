using System;
using System.Drawing;

using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Every hover tooltip in the panes, drawn the way Office draws its own.
    ///
    /// The owner, 2026-12-04: "I would also love to match the default tooltip format
    /// exactly. There should be a bold header, proper padding, and rounder corners."
    /// A WinForms ToolTip gives none of those -- one font, four pixels of padding and
    /// whatever corner the system hands out -- so the drawing is taken over here, exactly
    /// as <see cref="LoudTip"/> takes it over for the orange next-step tip.
    ///
    /// ## IT IS LIGHT IN BOTH THEMES, AND THAT IS NOT AN OVERSIGHT
    ///
    /// Office's own tooltips stay light gray with dark text inside a BLACK PowerPoint --
    /// the owner's screenshot of the Shape Effects tip is a light panel over a dark
    /// ribbon. A tooltip is an overlay rather than part of the pane, so it is allowed to
    /// ignore the theme, and matching Office means doing so. The background is the color
    /// he measured off that screenshot.
    ///
    /// ## OWNER DRAWING MEANS MEASURING TOO
    ///
    /// `OwnerDraw` hands over the paint but not the size, so a tip wider than Windows
    /// guessed is simply clipped. `Popup` settles the size from the real strings with the
    /// real fonts -- both of them, because the header is bold and the body is not.
    /// </summary>
    internal sealed class PaneTip : ToolTip
    {
        /// <summary>The background the owner measured off Office's own tooltip.</summary>
        private static readonly Color Fill = Color.FromArgb(0xEB, 0xEB, 0xEB);
        private static readonly Color HeadInk = Color.FromArgb(0x19, 0x19, 0x19);
        private static readonly Color BodyInk = Color.FromArgb(0x32, 0x32, 0x32);

        private readonly int _padX;
        private readonly int _padY;

        /// <summary>The gap between the header and the first paragraph.</summary>
        private readonly int _gap;

        private readonly Font _head;
        private readonly Font _body;

        private bool _rounded;

        private static readonly TextFormatFlags Format =
            TextFormatFlags.NoPrefix | TextFormatFlags.Left | TextFormatFlags.Top
            | TextFormatFlags.NoPadding;

        internal PaneTip(PaneTheme theme)
        {
            _padX = theme.S(11);
            _padY = theme.S(9);
            _gap = theme.S(7);

            // ONE PAIR OF FONTS FOR MEASURING AND DRAWING. Popup has no font to offer and
            // Draw does, so taking each event's own would size the tip with one font and
            // paint it with another -- a clipped last line, intermittently.
            _head = new Font("Segoe UI", theme.Points(9f), FontStyle.Bold);
            _body = new Font("Segoe UI", theme.Points(9f));

            OwnerDraw = true;
            InitialDelay = 400;
            ReshowDelay = 120;
            AutoPopDelay = 20000;   // long enough to read the second paragraph
            Popup += OnPopup;
            Draw += OnDraw;
        }

        /// <summary>
        /// Splits what <see cref="Tips.Write"/> built back into its header and its body.
        ///
        /// Write joins them with a BLANK LINE, which is how a single-font tooltip has to
        /// show a heading. Drawing it ourselves, the blank line would be spacing on top of
        /// the spacing we already add, so it is taken out here rather than in Write --
        /// every tip in the pane goes through Write, and a tip is also read as a plain
        /// string by the harnesses.
        /// </summary>
        private static void Split(string text, out string head, out string body)
        {
            head = text ?? string.Empty;
            body = string.Empty;
            if (head.Length == 0) return;

            int line = head.IndexOf('\n');
            if (line < 0) return;

            body = head.Substring(line + 1).TrimStart('\r', '\n');
            head = head.Substring(0, line).TrimEnd('\r');
        }

        private Size Measure(Graphics g, string text)
        {
            string head, body;
            Split(text, out head, out body);

            // A tall proposed box and no WordBreak: Tips.Write has already wrapped the
            // paragraphs to a fixed column, so the line breaks are the ones it chose.
            Size h = TextRenderer.MeasureText(g, head, _head, new Size(900, 2000), Format);
            Size b = body.Length == 0
                   ? Size.Empty
                   : TextRenderer.MeasureText(g, body, _body, new Size(900, 2000), Format);

            int width = Math.Max(h.Width, b.Width) + _padX * 2;
            int height = h.Height + (body.Length == 0 ? 0 : _gap + b.Height) + _padY * 2;
            return new Size(width, height);
        }

        private void OnPopup(object sender, PopupEventArgs e)
        {
            try
            {
                Round();
                string text = GetToolTip(e.AssociatedControl);
                if (string.IsNullOrEmpty(text)) return;
                using (Graphics g = e.AssociatedControl.CreateGraphics())
                    e.ToolTipSize = Measure(g, text);
            }
            catch (Exception ex) { Log.Error("sizing a tooltip", ex); }
        }

        private void OnDraw(object sender, DrawToolTipEventArgs e)
        {
            try
            {
                using (var back = new SolidBrush(Fill)) e.Graphics.FillRectangle(back, e.Bounds);

                string head, body;
                Split(e.ToolTipText, out head, out body);

                var where = new Rectangle(e.Bounds.Left + _padX, e.Bounds.Top + _padY,
                                          e.Bounds.Width - _padX * 2,
                                          e.Bounds.Height - _padY * 2);

                Size h = TextRenderer.MeasureText(e.Graphics, head, _head,
                                                  new Size(where.Width, 2000), Format);
                TextRenderer.DrawText(e.Graphics, head, _head, where, HeadInk, Format);

                if (body.Length == 0) return;
                var under = new Rectangle(where.Left, where.Top + h.Height + _gap,
                                          where.Width, where.Height - h.Height - _gap);
                TextRenderer.DrawText(e.Graphics, body, _body, under, BodyInk, Format);
            }
            catch (Exception ex) { Log.Error("drawing a tooltip", ex); }
        }

        private const int DwmWindowCornerPreference = 33;
        private const int DwmRound = 2;

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr window, int attribute,
                                                        ref int value, int size);

        /// <summary>
        /// Asks the compositor for the larger corner radius, once.
        ///
        /// THE ROUNDING CANNOT BE PAINTED. `OwnerDraw` gives us the client rectangle and
        /// nothing outside it, so a corner we leave unpainted is not transparent -- it is
        /// whatever the tooltip window already had there. The shape of the WINDOW is a
        /// compositor property, and `DWMWA_WINDOW_CORNER_PREFERENCE` is the only way to
        /// set it without replacing the tooltip with a form of our own.
        ///
        /// The handle is internal to ToolTip, so it comes out by reflection. A failure
        /// here is cosmetic -- square corners -- which is why it is swallowed after one
        /// log line rather than allowed to stop a tooltip from showing. Windows 10 has
        /// no such attribute and returns a failure code, which is the same outcome.
        /// </summary>
        private void Round()
        {
            if (_rounded) return;
            _rounded = true;
            try
            {
                PropertyInfo handle = typeof(ToolTip).GetProperty(
                    "Handle", BindingFlags.NonPublic | BindingFlags.Instance);
                if (handle == null) { Log.Write("tooltip: no Handle property to round"); return; }

                var window = (IntPtr)handle.GetValue(this, null);
                if (window == IntPtr.Zero) { _rounded = false; return; }

                int round = DwmRound;
                DwmSetWindowAttribute(window, DwmWindowCornerPreference, ref round, sizeof(int));
            }
            catch (Exception ex) { Log.Error("rounding the tooltip corners", ex); }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _head.Dispose(); } catch { }
                try { _body.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }
    }
}
