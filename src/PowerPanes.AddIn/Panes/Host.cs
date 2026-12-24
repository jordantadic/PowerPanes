using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// PowerPoint's own window, so a dialog opens where the presenter is looking.
    ///
    /// WITHOUT AN OWNER WINDOWS IS FREE TO PUT THE BOX ON WHICHEVER SCREEN IT LIKES. During
    /// testing it landed on a switched-off monitor, where PowerPoint simply appeared to
    /// freeze until the invisible dialog was dismissed -- a failure that looks exactly like
    /// a hung add-in and is nothing of the sort.
    ///
    /// IT LIVES HERE RATHER THAN IN Connect BECAUSE THE PANES SHOW DIALOGS TOO. This was a
    /// private method on Connect, used by the ribbon's Split and Merge buttons, while the
    /// same two commands reached from the pane showed their reports with no owner at all --
    /// so the hazard above was fixed on one path and left open on the other. Removing those
    /// ribbon buttons on 2026-11-30 would have deleted the only copy; it is shared instead.
    /// </summary>
    internal static class Host
    {
        internal static IWin32Window Owner(dynamic application)
        {
            try
            {
                if (application == null) return null;

                // NOT Application.HWND. It raises "Error while invoking HWND" on this
                // build -- the owner's log carried one of those every time a PowerPath
                // dialog or report opened -- so every message box has been ownerless, which
                // is the thing this method exists to prevent. PowerPoint's editing frame is
                // a window of class PPTFrameClass, and finding it needs nothing from the
                // object model at all.
                IntPtr handle = Frame();
                return handle == IntPtr.Zero ? null : new Window(handle);
            }
            catch (Exception ex)
            {
                Log.Error("finding PowerPoint's window", ex);
                return null;
            }
        }

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr value);
        private delegate bool EnumWindowsProc(IntPtr window, IntPtr value);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern int GetClassName(IntPtr window, StringBuilder text, int length);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr window);

        [DllImport("user32.dll")]
        private static extern int GetWindowThreadProcessId(IntPtr window, out int process);

        /// <summary>
        /// PowerPoint's editing frame, found by window class. Measured 2026-12-02 by
        /// enumerating windows: the frame is `PPTFrameClass` and a running slide show is
        /// `screenClass`. Only windows belonging to THIS process count, so a second copy of
        /// PowerPoint cannot end up owning our dialog.
        /// </summary>
        private static IntPtr Frame()
        {
            IntPtr mineFound = IntPtr.Zero, anyFound = IntPtr.Zero;
            int mine = System.Diagnostics.Process.GetCurrentProcess().Id;
            try
            {
                EnumWindows(delegate (IntPtr window, IntPtr unused)
                {
                    if (!IsWindowVisible(window)) return true;
                    var name = new StringBuilder(64);
                    GetClassName(window, name, name.Capacity);
                    if (name.ToString() != "PPTFrameClass") return true;
                    if (anyFound == IntPtr.Zero) anyFound = window;
                    int owner;
                    GetWindowThreadProcessId(window, out owner);
                    if (owner != mine) return true;
                    mineFound = window;
                    return false;
                }, IntPtr.Zero);
            }
            catch (Exception ex) { Log.Error("finding PowerPoint's frame window", ex); }

            // THIS PROCESS FIRST, AND ANY POWERPOINT SECOND.
            //
            // An add-in runs in PowerPoint's own process, so the first answer is the right
            // one and the fallback never fires in the field. It exists because a test
            // driving the add-in from OUTSIDE -- which is the only way this assembly can be
            // exercised without installing it -- is in the wrong process by definition, and
            // a guard that cannot be tested is a guard nobody checks. Owning a dialog with
            // some PowerPoint window beats owning it with none.
            return mineFound != IntPtr.Zero ? mineFound : anyFound;
        }

        private class Window : IWin32Window
        {
            private readonly IntPtr _handle;
            internal Window(IntPtr handle) { _handle = handle; }
            public IntPtr Handle { get { return _handle; } }
        }
    }
}
