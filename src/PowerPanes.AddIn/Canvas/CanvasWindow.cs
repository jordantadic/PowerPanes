using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;

namespace PowerPanes.AddIn.Canvas
{
    /// <summary>
    /// The three Win32 questions every canvas gesture has to ask: is PowerPoint in
    /// front, what has the keyboard, and where is the slide area on screen.
    ///
    /// SlidePan AND Shortcuts EACH CARRY THEIR OWN COPY OF THE FIRST TWO, and they are
    /// deliberately left alone. PowerPan took four rounds of live measurement to get
    /// right and the owner has it working; putting it on a shared code path to save
    /// sixteen lines would risk the one feature in here that was hard to earn. This is
    /// where a consolidation should land if those two are ever opened for another
    /// reason -- not a reason to open them.
    /// </summary>
    internal static class CanvasWindow
    {
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

        [DllImport("user32.dll")]
        private static extern bool GetGUIThreadInfo(uint thread, ref GuiThreadInfo info);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr parent, EnumWindowsProc callback, IntPtr data);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder name, int length);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr window, out Rect rect);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr window);

        private delegate bool EnumWindowsProc(IntPtr window, IntPtr data);

        [StructLayout(LayoutKind.Sequential)]
        private struct Rect { public int Left, Top, Right, Bottom; }

        [StructLayout(LayoutKind.Sequential)]
        private struct GuiThreadInfo
        {
            public int Size;
            public int Flags;
            public IntPtr Active, Focus, Capture, MenuOwner, MoveSize, Caret;
            public int Left, Top, Right, Bottom;
        }

        private static readonly int OurProcessId =
            System.Diagnostics.Process.GetCurrentProcess().Id;

        /// <summary>
        /// True when the window with the keyboard belongs to this process -- which is
        /// PowerPoint, since this code runs inside it. Cheaper and more reliable than
        /// comparing window handles, which change as documents open and close.
        /// </summary>
        internal static bool InFront()
        {
            IntPtr front = GetForegroundWindow();
            if (front == IntPtr.Zero) return false;
            uint owner;
            GetWindowThreadProcessId(front, out owner);
            return owner == (uint)OurProcessId;
        }

        /// <summary>
        /// The window with the keyboard focus. GetFocus only answers for the CALLING
        /// thread, which is never the one being typed into; GetGUIThreadInfo with a
        /// thread of zero asks about the foreground one.
        /// </summary>
        internal static IntPtr Focused()
        {
            var info = new GuiThreadInfo();
            info.Size = Marshal.SizeOf(typeof(GuiThreadInfo));
            return GetGUIThreadInfo(0, ref info) ? info.Focus : IntPtr.Zero;
        }

        /// <summary>
        /// The slide area, as the largest visible mdiClass window under the frame. It
        /// is the MDI child frame, so it also covers the thumbnail strip, the rulers
        /// and the notes pane -- there are no child windows for those to find.
        /// </summary>
        internal static bool TrySlideArea(out Rectangle area)
        {
            area = Rectangle.Empty;
            IntPtr frame = GetForegroundWindow();
            if (frame == IntPtr.Zero) return false;

            Rectangle best = Rectangle.Empty;
            EnumChildWindows(frame, delegate (IntPtr child, IntPtr data)
            {
                var name = new StringBuilder(64);
                GetClassName(child, name, name.Capacity);
                if (name.ToString() != "mdiClass" || !IsWindowVisible(child)) return true;
                Rect r;
                if (!GetWindowRect(child, out r)) return true;
                var found = Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
                if (found.Width * (long)found.Height > best.Width * (long)best.Height) best = found;
                return true;
            }, IntPtr.Zero);

            if (best.Width < 80 || best.Height < 80) return false;
            area = best;
            return true;
        }

        private const int PpViewSlidePane = 1;
        private const int PpSelectionSlides = 1;

        /// <summary>
        /// Makes the SLIDE pane the active one, and answers why not when it cannot.
        /// Null means the slide pane is active and the caller may proceed.
        ///
        /// THE WHOLE VIEW ANSWERS TO ONE WINDOW, BUT SCROLLING AND MEASURING ANSWER TO
        /// THE ACTIVE PANE. Click a thumbnail to change slides and the thumbnail strip
        /// becomes active -- and then PointsToScreenPixelsX and ScrollIntoView both
        /// raise COMException "Illegal value" rather than returning something wrong.
        /// SlidePan's comment has the full story; the owner reported it as having to
        /// click the slide once after every slide change.
        ///
        /// IT IS NOT DONE WHEN SEVERAL SLIDES ARE SELECTED. Measured: activating the
        /// slide pane collapses a multi-slide selection down to one. Somebody who has
        /// picked out a run of slides is doing slide work, so their selection survives
        /// and the key goes back to them.
        /// </summary>
        internal static string EnsureSlidePane(dynamic window)
        {
            dynamic active = window.ActivePane;
            if (active != null && Convert.ToInt32(active.ViewType) == PpViewSlidePane) return null;

            if (SelectedSlides(window) > 1) return "several slides are selected";

            dynamic panes = window.Panes;
            int count = Convert.ToInt32(panes.Count);
            for (int i = 1; i <= count; i++)
            {
                dynamic pane = panes.Item(i);
                if (Convert.ToInt32(pane.ViewType) != PpViewSlidePane) continue;
                pane.Activate();
                return null;
            }
            return "there is no slide pane in this view";
        }

        /// <summary>
        /// How many slides are picked out in the thumbnail strip, or 0 when the
        /// selection is not slides at all. Anything unanswerable counts as 0, which
        /// lets the pane be activated -- the safe way round, since the guard exists
        /// only to protect a selection that demonstrably exists.
        /// </summary>
        private static int SelectedSlides(dynamic window)
        {
            try
            {
                if (Convert.ToInt32(window.Selection.Type) != PpSelectionSlides) return 0;
                return Convert.ToInt32(window.Selection.SlideRange.Count);
            }
            catch { return 0; }
        }
    }
}
