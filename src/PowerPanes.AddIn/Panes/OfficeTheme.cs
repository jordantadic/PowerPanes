using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Automation;
using Microsoft.Win32;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Office's own theme: File, Options, General, Office Theme. Reading it, and changing it
    /// for every Office app.
    ///
    /// The owner, 2026-12-24: "I wanted the dark mode button to actually toggle the mode for
    /// all of the PowerPoint/Office products. I just wanted a shortcut to change that
    /// official Microsoft option in Office."
    ///
    /// ## Why this presses the buttons in the Options window
    ///
    /// There is no command for the theme. Twelve likely ids were put to GetEnabledMso and
    /// only ApplicationOptionsDialog exists, and the object model does not mention it.
    /// Writing the registry value is the usual script, and it only counts once each app has
    /// restarted; people who tried it also report Office putting the signed-in account's
    /// copy back over it. Switching Windows itself would drag every other app along.
    ///
    /// So this opens the real window, chooses the theme, and presses OK, through the same
    /// accessibility interface a screen reader uses. Office then does whatever it does when
    /// a person changes the setting, account included.
    ///
    /// ## When it cannot
    ///
    /// THE WINDOW IS LEFT OPEN, on the page that has the setting. The names looked for are
    /// the English ones, and a later Office may move things. Either way the button is then
    /// still a shortcut to the setting rather than a button that does nothing.
    /// </summary>
    internal static class OfficeTheme
    {
        // Office's own numbers for "UI Theme". 6 was read from a live install; the others are
        // as several published scripts agree on them.
        internal const int Colorful = 0, DarkGray = 3, Black = 4, White = 5,
                           FollowWindows = 6, NewColorful = 7;

        private const string OfficeKey = @"Software\Microsoft\Office\16.0\Common";
        private const string WindowsKey =
            @"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize";

        private static volatile bool _busy;

        /// <summary>True from the press until the Options window has been dealt with.</summary>
        internal static bool Busy { get { return _busy; } }

        // ---------------- reading ----------------

        internal static bool IsDark()
        {
            return Dark(Current(), WindowsIsDark());
        }

        /// <summary>
        /// Anything unexpected counts as light: a light pane in a dark window is merely ugly,
        /// while a dark pane in a light window can be unreadable.
        /// </summary>
        internal static bool Dark(int theme, bool windowsIsDark)
        {
            if (theme == DarkGray || theme == Black) return true;
            return theme == FollowWindows && windowsIsDark;
        }

        /// <summary>A missing value means nobody has chosen, and Office then follows Windows.</summary>
        private static int Current()
        {
            return Read(OfficeKey, "UI Theme", FollowWindows);
        }

        private static bool WindowsIsDark()
        {
            return Read(WindowsKey, "AppsUseLightTheme", 1) == 0;
        }

        private static int Read(string path, string name, int otherwise)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(path))
                {
                    object value = key == null ? null : key.GetValue(name);
                    return value == null ? otherwise : Convert.ToInt32(value);
                }
            }
            catch (Exception ex) { Log.Error("reading " + name, ex); return otherwise; }
        }

        // ---------------- changing ----------------

        /// <summary>
        /// Which theme to ask for. The one being left is remembered, so pressing the button
        /// twice ends where it started: somebody on "Use system setting" or Dark Gray gets
        /// that back rather than being moved to Black for good.
        /// </summary>
        internal static int Target(bool wantDark, int remembered, bool windowsIsDark)
        {
            if (remembered >= 0 && Dark(remembered, windowsIsDark) == wantDark) return remembered;
            return wantDark ? Black : White;
        }

        private static string NameOf(int theme)
        {
            switch (theme)
            {
                case DarkGray: return "Dark Gray";
                case Black: return "Black";
                case White: return "White";
                case FollowWindows: return "Use system setting";
                default: return "Colorful";
            }
        }

        /// <summary>Called on PowerPoint's own thread, from the ribbon.</summary>
        internal static void SetDark(object application, bool dark)
        {
            if (_busy) return;
            int current = Current();
            bool windowsIsDark = WindowsIsDark();
            if (Dark(current, windowsIsDark) == dark) return;

            int target = Target(dark, Settings.ReadInt(Settings.OtherOfficeTheme, -1), windowsIsDark);
            Log.Write("Office theme: " + NameOf(current) + " to " + NameOf(target));

            // THE WATCHER STARTS FIRST, ON ITS OWN THREAD. Opening the window may not return
            // until the window has closed again, and accessibility calls into the same
            // process are only safe from a thread that is not running the window.
            var already = new HashSet<IntPtr>(Dialogs());
            var worker = new Thread(delegate () { Work(already, current, target); })
            { IsBackground = true, Name = "PowerPanes Office theme" };
            worker.SetApartmentState(ApartmentState.MTA);
            _busy = true;
            worker.Start();

            if (!Mso.Execute(application, Mso.Options))
            {
                Log.Write("Office theme: PowerPoint would not open its Options window");
                _busy = false;              // which is also what stops the watcher
            }
        }

        private static void Work(HashSet<IntPtr> already, int current, int target)
        {
            try
            {
                IntPtr dialog = IntPtr.Zero;
                if (!Until(10000, delegate
                {
                    foreach (IntPtr window in Dialogs())
                        if (!already.Contains(window)) { dialog = window; return true; }
                    return false;
                }))
                {
                    Log.Write("Office theme: the Options window never appeared");
                    return;
                }

                string problem = Choose(AutomationElement.FromHandle(dialog), NameOf(target));
                if (problem != null)
                {
                    Log.Write("Office theme: " + problem + "; leaving the Options window open");
                    // Still counted as busy, so the panes are not rebuilt under an open window.
                    Until(600000, delegate { return !IsWindow(dialog); });
                    return;
                }

                if (!Until(5000, delegate { return !IsWindow(dialog) || !IsWindowVisible(dialog); }))
                {
                    Log.Write("Office theme: pressed OK and the Options window is still open");
                    return;
                }
                bool stored = Until(3000, delegate { return Current() != current; });
                Log.Write("Office theme: Office " + (stored
                    ? "now has " + Current() : "still has " + Current() + " stored after OK"));
                Settings.WriteInt(Settings.OtherOfficeTheme, current);
            }
            catch (Exception ex) { Log.Error("changing the Office theme", ex); }
            finally { _busy = false; }
        }

        /// <summary>Picks the theme and presses OK. Returns what went wrong, or null.</summary>
        private static string Choose(AutomationElement dialog, string theme)
        {
            AutomationElement list = null;
            if (!Until(6000, delegate
            {
                list = Find(dialog, ControlType.ComboBox, delegate (string name)
                { return name.IndexOf("Office Theme", StringComparison.OrdinalIgnoreCase) >= 0; });
                return list != null;
            }))
                return "no Office Theme list among: " + Names(dialog, ControlType.ComboBox);

            object pattern;
            if (!list.TryGetCurrentPattern(ExpandCollapsePattern.Pattern, out pattern))
                return "the Office Theme list cannot be opened";
            var opener = (ExpandCollapsePattern)pattern;
            opener.Expand();

            // The items can belong to the list or to a pop-up window of their own.
            AutomationElement item = null;
            Predicate<string> wanted = delegate (string name)
            { return string.Equals(name.Trim(), theme, StringComparison.OrdinalIgnoreCase); };
            Until(3000, delegate
            {
                item = Find(list, ControlType.ListItem, wanted) ?? Find(dialog, ControlType.ListItem, wanted);
                if (item != null) return true;
                foreach (IntPtr window in OwnWindows())
                {
                    if (!ClassOf(window).StartsWith("Net UI", StringComparison.Ordinal)) continue;
                    item = Find(AutomationElement.FromHandle(window), ControlType.ListItem, wanted);
                    if (item != null) return true;
                }
                return false;
            });
            if (item == null)
            {
                string offered = Names(list, ControlType.ListItem);
                Fold(opener);
                return "no \"" + theme + "\" in the list, which offers: " + offered;
            }

            if (item.TryGetCurrentPattern(SelectionItemPattern.Pattern, out pattern))
                ((SelectionItemPattern)pattern).Select();
            else if (item.TryGetCurrentPattern(InvokePattern.Pattern, out pattern))
                ((InvokePattern)pattern).Invoke();
            else { Fold(opener); return "\"" + theme + "\" cannot be selected"; }
            Fold(opener);

            // READ IT BACK BEFORE PRESSING OK. A selection that was accepted and ignored
            // would otherwise close the window and look like a button that does nothing.
            if (list.TryGetCurrentPattern(ValuePattern.Pattern, out pattern))
            {
                var shown = (ValuePattern)pattern;
                if (!Until(1500, delegate { return wanted(shown.Current.Value ?? string.Empty); }))
                    return "chose \"" + theme + "\" but the list shows \"" + shown.Current.Value + "\"";
            }

            AutomationElement ok = Find(dialog, ControlType.Button,
                delegate (string name) { return name == "OK"; });
            if (ok == null || !ok.TryGetCurrentPattern(InvokePattern.Pattern, out pattern))
                return "no OK button among: " + Names(dialog, ControlType.Button);
            ((InvokePattern)pattern).Invoke();
            return null;
        }

        private static void Fold(ExpandCollapsePattern list)
        {
            try
            {
                if (list.Current.ExpandCollapseState != ExpandCollapseState.Collapsed) list.Collapse();
            }
            catch (Exception ex) { Log.Write("Office theme: folding the list: " + ex.Message); }
        }

        private static AutomationElement Find(AutomationElement within, ControlType type,
                                              Predicate<string> name)
        {
            foreach (AutomationElement found in within.FindAll(TreeScope.Descendants,
                         new PropertyCondition(AutomationElement.ControlTypeProperty, type)))
            {
                try { if (name(found.Current.Name ?? string.Empty)) return found; }
                catch (ElementNotAvailableException) { }
            }
            return null;
        }

        /// <summary>For the log, so that one failed press says what was there instead.</summary>
        private static string Names(AutomationElement within, ControlType type)
        {
            var names = new List<string>();
            try
            {
                foreach (AutomationElement found in within.FindAll(TreeScope.Descendants,
                             new PropertyCondition(AutomationElement.ControlTypeProperty, type)))
                    names.Add("\"" + found.Current.Name + "\"");
            }
            catch (Exception ex) { names.Add(ex.Message); }
            return names.Count == 0 ? "(none)" : string.Join(", ", names);
        }

        private static bool Until(int milliseconds, Func<bool> done)
        {
            int started = Environment.TickCount;
            while (true)
            {
                if (done()) return true;
                if (!_busy || unchecked(Environment.TickCount - started) > milliseconds) return false;
                Thread.Sleep(50);
            }
        }

        // ---------------- windows ----------------

        private static List<IntPtr> Dialogs()
        {
            return OwnWindows().FindAll(delegate (IntPtr window)
            { return ClassOf(window) == "NUIDialog"; });
        }

        private static List<IntPtr> OwnWindows()
        {
            var windows = new List<IntPtr>();
            uint us = GetCurrentProcessId();
            EnumWindows(delegate (IntPtr window, IntPtr unused)
            {
                uint process;
                GetWindowThreadProcessId(window, out process);
                if (process == us && IsWindowVisible(window)) windows.Add(window);
                return true;
            }, IntPtr.Zero);
            return windows;
        }

        private static string ClassOf(IntPtr window)
        {
            var name = new StringBuilder(128);
            GetClassName(window, name, name.Capacity);
            return name.ToString();
        }

        private delegate bool EnumProc(IntPtr window, IntPtr unused);

        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumProc each, IntPtr unused);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder name, int size);
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentProcessId();
    }
}
