using System;
using System.Drawing;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Canvas
{
    /// <summary>
    /// An all-but-invisible window laid over the slide, which exists to take the drag
    /// away from PowerPoint.
    ///
    /// WHY A WINDOW AND NOT A HOOK. The drag has to be hidden from PowerPoint, or holding
    /// space and dragging would rubber-band a selection or, worse, MOVE the shape under
    /// the pointer. A low-level mouse hook could swallow the messages, but it swallows
    /// them everywhere -- a bug in it takes the mouse out across the whole desktop -- and
    /// it cannot change the cursor, because SetCursor only affects the calling thread and
    /// a WH_MOUSE_LL hook runs in ours, not in PowerPoint's. A window on top has neither
    /// problem: it receives the drag because it is there, it carries its own cursor, and
    /// when it is hidden nothing anywhere is intercepted.
    ///
    /// It must not take the focus. WS_EX_NOACTIVATE and ShowWithoutActivation keep
    /// PowerPoint active underneath, so the title bar does not gray out and the spacebar
    /// keeps arriving where it was going.
    /// </summary>
    internal class PanOverlay : Form
    {
        private const int WsExNoActivate = 0x08000000;
        private const int WsExToolWindow = 0x00000080;

        /// <summary>Raised on each drag step, with the total movement since the press.</summary>
        internal event Action<Point> Dragged;

        /// <summary>Raised when the button goes down, so the pan can take its bearings.</summary>
        internal event Action Started;

        /// <summary>
        /// Raised on release, with the final movement. Separate from Dragged because the
        /// steps in between are throttled -- each one repaints the slide -- so the last
        /// one before the button comes up is whichever happened to fall inside the
        /// window, and without this the view settles a few pixels from the pointer.
        /// </summary>
        internal event Action<Point> Finished;

        private bool _dragging;
        private Point _origin;

        internal PanOverlay()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            TopMost = true;
            // Visible enough to be a window and take the mouse, far too faint to see. A
            // fully transparent layered window is not reliably hit-tested.
            AllowTransparency = true;
            Opacity = 0.02;
            BackColor = Color.Black;
            Cursor = Cursors.SizeAll;
        }

        /// <summary>Keeps PowerPoint the active window when this appears over it.</summary>
        protected override bool ShowWithoutActivation { get { return true; } }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= WsExNoActivate | WsExToolWindow;
                return cp;
            }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            _dragging = true;
            _origin = PointToScreen(e.Location);
            Capture = true;
            var started = Started;
            if (started != null) started();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!_dragging) return;
            Point now = PointToScreen(e.Location);
            var dragged = Dragged;
            if (dragged != null) dragged(new Point(now.X - _origin.X, now.Y - _origin.Y));
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (!_dragging) return;
            _dragging = false;
            Capture = false;
            Point now = PointToScreen(e.Location);
            var finished = Finished;
            if (finished != null) finished(new Point(now.X - _origin.X, now.Y - _origin.Y));
        }

        internal void Stop()
        {
            _dragging = false;
            Capture = false;
        }
    }
}
