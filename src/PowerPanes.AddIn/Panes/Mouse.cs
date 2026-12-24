using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Is the user holding a mouse button down right now?
    ///
    /// WHY AN ADD-IN HAS TO ASK. PowerPoint arms a shape drag on the mouse DOWN and
    /// finishes it on the mouse UP, and between those two it is holding the mouse
    /// capture. Anything the add-in does in that gap that changes the window layout --
    /// docking a task pane, deleting one, changing its width -- or that re-enters the
    /// object model from a timer can cost PowerPoint that capture. It then never sees the
    /// UP, so it goes on dragging: the shape sticks to the cursor and follows it around
    /// with no button held. The owner reported exactly that on 2026-11-30, reproducible on
    /// the first click of a fresh session, and the add-in log shows the panes being docked
    /// about four seconds into every cold start -- which is where a first click lands.
    ///
    /// GetAsyncKeyState, NOT Control.MouseButtons: WinForms answers for messages this
    /// process has seen, and the click being asked about belongs to PowerPoint's window,
    /// not to ours. The physical state is the question, so ask the OS. It is also free,
    /// which matters when a 300ms poll asks it all day.
    ///
    /// The high bit is "down now". The low bit is "pressed since last asked" and is
    /// deliberately ignored -- it is a latch that the first caller clears, so two callers
    /// sharing it would each see half the presses.
    /// </summary>
    internal static class Mouse
    {
        private const int VkLeftButton = 0x01;
        private const int VkRightButton = 0x02;
        private const int VkMiddleButton = 0x04;

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int key);

        private static bool Down(int key) { return (GetAsyncKeyState(key) & 0x8000) != 0; }

        // WHICH GUARD IS DOING THE WORK IS A QUESTION THE LOG SHOULD ANSWER. The first
        // version of this logged only the pane-docking case, and after the fix landed that
        // line never appeared once -- so the symptom was gone with no record of what had
        // stopped it. Each caller now names itself and is reported the first time it skips,
        // once per session, which is enough to tell a poll tick from a selection-change
        // read without writing a line every 300ms for as long as a drag lasts.
        private static readonly HashSet<string> Said = new HashSet<string>();

        /// <summary>
        /// True when the add-in should leave PowerPoint alone, because a button is held.
        /// Names what is being skipped for the log, and reports each caller once.
        /// </summary>
        internal static bool Busy(string what)
        {
            if (!ButtonDown) return false;
            if (Said.Add(what)) Log.Write("skipped " + what + " while a mouse button was down");
            return true;
        }

        /// <summary>
        /// True while any mouse button is held. All three are asked about rather than just
        /// the left one: a middle-button drag pans and a right-button drag opens a menu,
        /// and both are times when the add-in has nothing useful to say and something to
        /// break. Note that VK_LBUTTON follows the system's button swap, so this is the
        /// PRIMARY button whichever hand the owner uses it with.
        /// </summary>
        internal static bool ButtonDown
        {
            get { return Down(VkLeftButton) || Down(VkRightButton) || Down(VkMiddleButton); }
        }
    }
}
