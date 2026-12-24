using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PowerPanes.AddIn.Panes;

namespace PowerPanes.AddIn.Canvas
{
    /// <summary>
    /// Ctrl+Shift+C, Ctrl+Shift+V, and Ctrl+Shift+Alt+V for PowerPaint's Pick Up, Paint
    /// and PowerPaste.
    ///
    /// THESE TWO ARE ALREADY TAKEN -- by PowerPoint's own format painter, which is
    /// exactly the thing this pane replaces. Taking them over is the owner's decision
    /// (2026-11-27), made with that said out loud, and it is the reason they were worth
    /// taking: the muscle memory is already there and it now carries size, position,
    /// adjustments and animation rather than formatting alone.
    ///
    /// A modifier combination is a far smaller thing to claim than the pan's bare
    /// spacebar, so there is no moving target here: the claim is held for as long as
    /// PowerPoint is the front window and dropped when it is not. No key is ever taken
    /// from another application while that application is in use.
    ///
    /// If something else on the machine already owns a combination, RegisterHotKey
    /// fails, it is logged once, and that shortcut simply does not exist. The buttons
    /// are still there.
    /// </summary>
    internal sealed class Shortcuts : IDisposable
    {
        // 0xBEE3..0xBEE6 belong to PowerPick and 0xBEEF to PowerPan. Ids are per
        // window, but they are kept distinct across the add-in so a stray log line
        // names one thing only.
        private const int CopyId = 0xBEE1, PasteId = 0xBEE2, PastePlaceId = 0xBEE8;
        private const int GroupId = 0xBEE9, UngroupId = 0xBEEA;
        private const uint VkC = 0x43, VkV = 0x56, VkG = 0x47;
        private const int WatchMs = 100;

        private readonly Timer _watch;
        private HotkeyWindow _window;
        private bool _claimed;
        private bool _refused;
        private bool _groupClaimed;
        private bool _groupRefused;

        internal Shortcuts()
        {
            _watch = new Timer { Interval = WatchMs };
            _watch.Tick += delegate { Poll(); };
        }

        internal void Attach()
        {
            try
            {
                _window = new HotkeyWindow();
                _window.Pressed = OnPressed;
            }
            catch (Exception ex) { Log.Error("creating the shortcut window", ex); return; }
            _watch.Start();
            Log.Write("shortcuts watching for Ctrl+Shift+C, Ctrl+Shift+V"
                      + " and Ctrl+Shift+Alt+V");
        }

        public void Dispose()
        {
            try { _watch.Stop(); _watch.Dispose(); } catch { }
            if (_window != null) { try { _window.Dispose(); } catch { } _window = null; }
        }

        /// <summary>
        /// Ctrl+G and Ctrl+Shift+G, held only while the last click was in PowerLayers. See
        /// <see cref="SelectionPane.HoldingGroupKeys"/> for why that is the test.
        /// </summary>
        private void PollGroup()
        {
            if (_groupRefused) return;
            bool want = SelectionPane.HoldingGroupKeys != null && PowerPointIsInFront()
                        && !(Control.FromHandle(FocusedWindow()) is TextBoxBase);
            if (want == _groupClaimed) return;

            if (!want)
            {
                _window.Release(GroupId);
                _window.Release(UngroupId);
                _groupClaimed = false;
                return;
            }

            bool group = _window.Claim(GroupId, HotkeyWindow.ModControl, VkG);
            bool ungroup = _window.Claim(UngroupId,
                                         HotkeyWindow.ModControl | HotkeyWindow.ModShift, VkG);
            _groupClaimed = group || ungroup;
            if (group && ungroup) return;
            _groupRefused = !_groupClaimed;
            Log.Write("could not claim " + (group ? "Ctrl+Shift+G" : ungroup ? "Ctrl+G"
                                                  : "Ctrl+G or Ctrl+Shift+G")
                      + ", error " + _window.LastError + " -- the right-click menu still works");
        }

        private void Poll()
        {
            if (_window == null) return;
            PollGroup();
            if (_refused) return;

            bool want = PowerPointIsInFront()
                        && !(Control.FromHandle(FocusedWindow()) is TextBoxBase);

            if (want == _claimed) return;

            if (want)
            {
                uint mods = HotkeyWindow.ModControl | HotkeyWindow.ModShift;
                bool copy = _window.Claim(CopyId, mods, VkC);
                bool paste = _window.Claim(PasteId, mods, VkV);

                // CTRL+SHIFT+ALT+V, BECAUSE CTRL+ALT+V IS PASTE SPECIAL. Measured, not
                // assumed: sending Ctrl+Alt+V with PowerPoint frontmost opens a window
                // titled "Paste Special". Taking Ctrl+Shift+C and Ctrl+Shift+V from the
                // format painter was a deliberate trade the owner made; taking a live
                // dialog as well was not worth it.
                bool place = _window.Claim(PastePlaceId,
                                           mods | HotkeyWindow.ModAlt, VkV);

                if (!copy || !paste || !place)
                {
                    // Said once. A 100ms timer retrying forever would fill the log.
                    _refused = true;
                    var missing = new System.Collections.Generic.List<string>();
                    if (!copy) missing.Add("Ctrl+Shift+C");
                    if (!paste) missing.Add("Ctrl+Shift+V");
                    if (!place) missing.Add("Ctrl+Shift+Alt+V");
                    Log.Write("could not claim " + string.Join(", ", missing.ToArray())
                              + ", error " + _window.LastError
                              + " -- the buttons still work");
                }
                _claimed = copy || paste || place;
            }
            else
            {
                _window.Release(CopyId);
                _window.Release(PasteId);
                _window.Release(PastePlaceId);
                _claimed = false;
            }
        }

        private void OnPressed(int id)
        {
            if (id == GroupId || id == UngroupId)
            {
                SelectionPane layers = SelectionPane.HoldingGroupKeys;
                if (layers != null) layers.Group(id == UngroupId);
                return;
            }

            PainterSection painter = PainterSection.Current;
            if (painter == null)
            {
                Log.Write("shortcut pressed with no Format pane to send it to");
                return;
            }
            if (id == CopyId) painter.CopyFromShortcut();
            else if (id == PasteId) painter.PasteFromShortcut();
            else if (id == PastePlaceId) painter.PasteInPlaceFromShortcut();
        }

        // ---------------- the same two questions the pan asks ----------------

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

        [DllImport("user32.dll")]
        private static extern bool GetGUIThreadInfo(uint thread, ref GuiThreadInfo info);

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

        private static bool PowerPointIsInFront()
        {
            IntPtr front = GetForegroundWindow();
            if (front == IntPtr.Zero) return false;
            uint owner;
            GetWindowThreadProcessId(front, out owner);
            return owner == (uint)OurProcessId;
        }

        /// <summary>
        /// GetFocus answers for the CALLING thread, which is never the one being typed
        /// into. GetGUIThreadInfo with a thread of zero asks about the foreground one.
        /// </summary>
        private static IntPtr FocusedWindow()
        {
            var info = new GuiThreadInfo();
            info.Size = Marshal.SizeOf(typeof(GuiThreadInfo));
            return GetGUIThreadInfo(0, ref info) ? info.Focus : IntPtr.Zero;
        }
    }
}
