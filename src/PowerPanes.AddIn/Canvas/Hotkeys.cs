using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Canvas
{
    /// <summary>
    /// A message-only window that receives WM_HOTKEY, and the RegisterHotKey plumbing
    /// around it.
    ///
    /// RegisterHotKey can post to the thread queue instead of a window, but an add-in
    /// does not own PowerPoint's message loop and cannot read it, so the message needs a
    /// window of our own to land on.
    ///
    /// SHARED BY THE PAN AND THE SHORTCUTS, which want opposite things from it. The pan
    /// takes a BARE spacebar, so its claim has to be granted and withdrawn as the
    /// pointer moves -- a bare key held globally would take the space from every other
    /// application. The shortcuts take Ctrl+Shift combinations, which nothing else is
    /// going to miss, so they stay claimed for as long as PowerPoint is in front. That
    /// difference lives in the callers; this class only does as it is told.
    /// </summary>
    internal sealed class HotkeyWindow : NativeWindow, IDisposable
    {
        private const int WmHotkey = 0x0312;

        internal const uint ModAlt = 0x0001, ModControl = 0x0002,
                            ModShift = 0x0004, ModNoRepeat = 0x4000;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool RegisterHotKey(IntPtr window, int id, uint modifiers, uint key);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnregisterHotKey(IntPtr window, int id);

        private readonly HashSet<int> _held = new HashSet<int>();

        /// <summary>Called with the id of the hotkey that fired.</summary>
        internal Action<int> Pressed;

        internal HotkeyWindow()
        {
            // HWND_MESSAGE. Never shown, never in the task bar, still receives posted
            // messages.
            CreateHandle(new CreateParams { Parent = (IntPtr)(-3) });
        }

        internal bool IsHeld(int id) { return _held.Contains(id); }

        /// <summary>
        /// Takes a key, so whatever would otherwise receive it does not. Returns false
        /// if somebody else already owns the combination, which is a normal outcome and
        /// not an error -- the caller does without.
        /// </summary>
        internal bool Claim(int id, uint modifiers, uint key)
        {
            if (_held.Contains(id)) return true;
            if (!RegisterHotKey(Handle, id, modifiers | ModNoRepeat, key))
            {
                LastError = Marshal.GetLastWin32Error();
                return false;
            }
            _held.Add(id);
            return true;
        }

        internal int LastError { get; private set; }

        internal void Release(int id)
        {
            if (!_held.Contains(id)) return;
            try { UnregisterHotKey(Handle, id); }
            catch (Exception ex) { Log.Error("releasing hotkey " + id, ex); }
            _held.Remove(id);
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WmHotkey && Pressed != null)
            {
                int id = m.WParam.ToInt32();
                if (_held.Contains(id))
                {
                    try { Pressed(id); }
                    catch (Exception ex) { Log.Error("handling hotkey " + id, ex); }
                    return;
                }
            }
            base.WndProc(ref m);
        }

        public void Dispose()
        {
            foreach (int id in new List<int>(_held))
            {
                try { UnregisterHotKey(Handle, id); } catch { }
            }
            _held.Clear();
            try { DestroyHandle(); } catch { }
        }
    }
}
