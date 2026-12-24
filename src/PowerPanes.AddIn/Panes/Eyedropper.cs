using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Picks a color from anywhere on the screen, the way PowerPoint's own eyedropper does.
    ///
    /// It cannot work by handling mouse events: once the pointer leaves PowerPoint there are
    /// no mouse events to handle, and a control cannot capture the mouse across another
    /// application. So while it is picking it POLLS -- the cursor position, the pixel under
    /// it, and the state of the left button and Escape -- which is what lets it sample a
    /// browser window, a photograph, or another slide.
    ///
    /// The color is sampled from the screen, so it is whatever is actually displayed there:
    /// a semi-transparent shape samples as the blend, not as its own fill.
    /// </summary>
    internal class Eyedropper : Control
    {
        private const int VkLeftButton = 0x01;
        private const int VkEscape = 0x1B;

        [DllImport("user32.dll")] private static extern bool GetCursorPos(out POINT point);
        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr window);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr window, IntPtr dc);
        [DllImport("gdi32.dll")] private static extern int GetPixel(IntPtr dc, int x, int y);
        [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int key);

        private const int WhMouseLowLevel = 14;
        private const int WmLeftButtonDown = 0x0201;
        private const int WmLeftButtonUp = 0x0202;

        private delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int type, HookProc hook, IntPtr module, uint thread);
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr wParam, IntPtr lParam);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr GetModuleHandle(string module);

        [StructLayout(LayoutKind.Sequential)]
        private struct MOUSEHOOKSTRUCT { public POINT Point; public IntPtr Window; public uint HitTest; public IntPtr Extra; }

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X; public int Y; }

        private readonly Timer _poll;
        private PaneTheme _theme;
        private bool _hot;
        private bool _picking;
        private bool _armed;        // the click that STARTED picking must not also end it
        private Color _preview;

        // The hook is held in a field, not just passed to SetWindowsHookEx. A delegate
        // that only Windows holds a pointer to is collectable, and the process dies on the
        // next mouse move with no explanation anywhere.
        private HookProc _hook;
        private IntPtr _hookHandle = IntPtr.Zero;

        /// <summary>The color under the pointer while picking, for a live preview.</summary>
        internal event Action<Eyedropper, Color> Previewing;

        /// <summary>A color was picked. Not raised when picking is canceled.</summary>
        internal event Action<Eyedropper, Color> Picked;

        /// <summary>Picking ended, whether or not anything was picked.</summary>
        internal event Action<Eyedropper> Finished;

        internal Eyedropper(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint
                     | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            Size = new Size(22, 22);
            TabStop = false;

            _poll = new Timer { Interval = 25 };
            _poll.Tick += OnTick;
        }

        internal bool Picking { get { return _picking; } }

        internal void ApplyTheme(PaneTheme theme) { _theme = theme; Invalidate(); }

        protected override void OnMouseEnter(EventArgs e) { _hot = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hot = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); Invalidate(); }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (!Enabled) return;
            if (_picking) { Stop(); return; }
            _picking = true;
            _armed = false;
            Invalidate();
            _poll.Start();
            Hook();
        }

        /// <summary>
        /// Watches the mouse everywhere and EATS the click that picks.
        ///
        /// Without this the sampling click also lands on whatever is underneath: sampling a
        /// color from a slide deselected the shape being formatted, which is both useless
        /// and alarming. A low-level mouse hook is the only way to stop an input event
        /// reaching the window under the pointer. It also makes a fast click reliable --
        /// polling the button state at 25ms misses a click shorter than that, and a
        /// synthetic one always is.
        /// </summary>
        private void Hook()
        {
            try
            {
                _hook = OnMouseEverywhere;
                // A low-level hook is global: thread 0, and the module handle of whatever
                // is hosting us. Passing the managed thread id here would simply fail.
                _hookHandle = SetWindowsHookEx(WhMouseLowLevel, _hook, GetModuleHandle(null), 0);
                if (_hookHandle == IntPtr.Zero)
                    Log.Write("the eyedropper could not hook the mouse; its click will fall through");
            }
            catch (Exception ex) { Log.Error("hooking the mouse", ex); }
        }

        private void Unhook()
        {
            if (_hookHandle == IntPtr.Zero) return;
            try { UnhookWindowsHookEx(_hookHandle); } catch { }
            _hookHandle = IntPtr.Zero;
            _hook = null;
        }

        private IntPtr OnMouseEverywhere(int code, IntPtr message, IntPtr data)
        {
            if (code < 0 || !_picking || !_armed)
                return CallNextHookEx(_hookHandle, code, message, data);

            int kind = message.ToInt32();
            if (kind == WmLeftButtonDown)
            {
                var where = (MOUSEHOOKSTRUCT)Marshal.PtrToStructure(data, typeof(MOUSEHOOKSTRUCT));
                Color under = PixelAt(where.Point.X, where.Point.Y);
                // Finish on the UI thread: this runs inside Windows' input processing, and
                // anything slow here stalls the mouse for every application.
                BeginInvoke((MethodInvoker)delegate
                {
                    Stop();
                    var picked = Picked;
                    if (picked != null) picked(this, under);
                });
                return (IntPtr)1;
            }
            if (kind == WmLeftButtonUp) return (IntPtr)1;   // or the release lands anyway

            return CallNextHookEx(_hookHandle, code, message, data);
        }

        private void OnTick(object sender, EventArgs e)
        {
            try
            {
                if ((GetAsyncKeyState(VkEscape) & 0x8000) != 0) { Stop(); return; }

                // Only start listening for a click once the button that opened this is up
                // again, or the very click that started picking would also end it.
                if ((GetAsyncKeyState(VkLeftButton) & 0x8000) == 0) _armed = true;

                POINT where;
                if (!GetCursorPos(out where)) return;
                Color under = PixelAt(where.X, where.Y);
                if (under != _preview)
                {
                    _preview = under;
                    var preview = Previewing;
                    if (preview != null) preview(this, under);
                }

                // A crosshair while the pointer is over PowerPoint. Windows will not let an
                // application set another one's cursor, so this is as far as it goes.
                Cursor.Current = Cursors.Cross;
            }
            catch (Exception ex) { Log.Error("the eyedropper", ex); Stop(); }
        }

        private static Color PixelAt(int x, int y)
        {
            IntPtr screen = GetDC(IntPtr.Zero);
            try
            {
                int bgr = GetPixel(screen, x, y);
                if (bgr == -1) return Color.Empty;
                return Color.FromArgb(bgr & 0xFF, (bgr >> 8) & 0xFF, (bgr >> 16) & 0xFF);
            }
            finally { ReleaseDC(IntPtr.Zero, screen); }
        }

        internal void Stop()
        {
            if (!_picking) return;
            _picking = false;
            _poll.Stop();
            Unhook();
            Cursor.Current = Cursors.Default;
            Invalidate();
            var finished = Finished;
            if (finished != null) finished(this);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            var box = new Rectangle(0, 0, Width - 1, Height - 1);
            if (_picking || _hot)
                using (var fill = new SolidBrush(_picking
                           ? GlyphButton.Blend(_theme.Accent, _theme.Background, 0.28f)
                           : GlyphButton.Blend(_theme.Text, _theme.Background, 0.10f)))
                    g.FillRectangle(fill, box);
            if (_picking)
                using (var pen = new Pen(_theme.Accent))
                    g.DrawRectangle(pen, box);

            Color ink = !Enabled ? _theme.FieldBorder : _picking ? _theme.Accent : _theme.Text;
            Icons.Draw(g, Icon.Eyedropper, new Rectangle(0, 0, Width, Height), ink, _theme);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { try { Unhook(); _poll.Stop(); _poll.Dispose(); } catch { } }
            base.Dispose(disposing);
        }
    }
}
