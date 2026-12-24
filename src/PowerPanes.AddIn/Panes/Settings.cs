using System;
using Microsoft.Win32;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// The handful of yes/no answers the owner sets on the ribbon and expects to still be
    /// true tomorrow.
    ///
    /// HKCU, NOT A FILE. The add-in is already registered per-user in HKCU, so the settings
    /// live where the registration does and are backed up and roamed by the same mechanism.
    /// A file beside the DLL would be one more thing for the installer to know to keep.
    ///
    /// SEPARATE FROM WHICH PANES ARE OPEN RIGHT NOW. "Open PowerMove at startup" is a
    /// preference; "PowerMove is on screen" is a state, and the ribbon has a toggle button
    /// for it already. Collapsing the two would mean closing a pane for the afternoon
    /// silently rewrote what happens tomorrow morning -- and the owner's request names them
    /// as two different controls.
    /// </summary>
    internal static class Settings
    {
        private const string Key = @"Software\PowerPanes";

        internal const string StartupPlay = "Pane.StartupPlay";
        internal const string StartupMove = "Startup.PowerMove";
        internal const string StartupProperties = "Startup.PowerProperties";
        internal const string StartupLayers = "Startup.PowerLayers";

        internal const string MuteNewVideos = "Video.MuteOnInsert";
        internal const string AutoPlayNewVideos = "Video.AutoPlayOnInsert";

        /// <summary>
        /// How big the drawn buttons are, as a percentage. The only non-boolean setting, and
        /// the one the ribbon offers as a list rather than a checkbox -- see
        /// <see cref="PaneTheme.Scale"/>, which clamps whatever is found here.
        /// </summary>
        internal const string ButtonScale = "Pane.ButtonScale";

        /// <summary>Look for a new version once a day. On by default; see <see cref="Updates"/>.</summary>
        internal const string CheckForUpdates = "Update.Auto";

        /// <summary>When the last look was, in whole hours since 1970.</summary>
        internal const string LastUpdateCheck = "Update.LastCheckHours";

        /// <summary>
        /// The newest version that look found. A copy that knows it is behind looks again at
        /// every start, or the offer would vanish until tomorrow when PowerPoint closed.
        /// </summary>
        internal const string LatestVersion = "Update.Latest";

        /// <summary>
        /// Somewhere else to look for updates, for trying a release before it is public. Not
        /// on the ribbon; see docs/releasing.md.
        /// </summary>
        internal const string UpdateFeedOverride = "Update.Feed";

        /// <summary>
        /// The Office theme in use before the Dark mode button was last pressed, so that
        /// pressing it again goes back. See <see cref="OfficeTheme.Target"/>.
        /// </summary>
        internal const string OtherOfficeTheme = "Office.OtherTheme";

        /// <summary>
        /// PowerPath dims the Roadmap tiles for sections already presented, while a show
        /// is running. ON by default (owner, 2026-12-02): it was off on the reasoning that
        /// nothing should draw over a presentation uninvited, and his answer is that this
        /// is the point of the feature -- a roadmap that does not show progress is the
        /// thing he already had. It costs nothing on a deck with no Zoom tiles, which is
        /// every deck that is not a roadmap.
        /// </summary>
        internal const string ShowProgress = "Path.ShowProgress";

        /// <summary>
        /// The stored answer, or the fallback when nothing has been stored.
        ///
        /// A MISSING VALUE MUST READ AS THE DEFAULT, not as false. Three of these five
        /// default to ON, so treating absent as off would mean a fresh install behaved
        /// the opposite way from the one the owner asked for until they visited the
        /// ribbon -- and then it would look like the checkbox had been off all along.
        /// </summary>
        internal static bool Read(string name, bool fallback)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(Key))
                {
                    if (key == null) return fallback;
                    object value = key.GetValue(name);
                    if (value == null) return fallback;
                    return Convert.ToInt32(value) != 0;
                }
            }
            catch (Exception ex)
            {
                Log.Error("reading the setting " + name, ex);
                return fallback;
            }
        }

        internal static void Write(string name, bool value)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(Key))
                {
                    if (key != null) key.SetValue(name, value ? 1 : 0, RegistryValueKind.DWord);
                }
                Log.Write("setting " + name + " = " + value);
            }
            catch (Exception ex) { Log.Error("writing the setting " + name, ex); }
        }

        /// <summary>
        /// The same again for a number. Kept separate rather than generic because the
        /// boolean pair is what almost every caller wants, and a single Read returning
        /// object would push a cast onto all of them.
        /// </summary>
        internal static int ReadInt(string name, int fallback)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(Key))
                {
                    if (key == null) return fallback;
                    object value = key.GetValue(name);
                    if (value == null) return fallback;
                    return Convert.ToInt32(value);
                }
            }
            catch (Exception ex)
            {
                Log.Error("reading the setting " + name, ex);
                return fallback;
            }
        }

        /// <summary>A stored piece of text, or null.</summary>
        internal static string ReadText(string name)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(Key))
                    return key == null ? null : key.GetValue(name) as string;
            }
            catch (Exception ex)
            {
                Log.Error("reading the setting " + name, ex);
                return null;
            }
        }

        internal static void WriteText(string name, string value)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(Key))
                    if (key != null) key.SetValue(name, value);
            }
            catch (Exception ex) { Log.Error("writing the setting " + name, ex); }
        }

        internal static void WriteInt(string name, int value)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(Key))
                {
                    if (key != null) key.SetValue(name, value, RegistryValueKind.DWord);
                }
                Log.Write("setting " + name + " = " + value);
            }
            catch (Exception ex) { Log.Error("writing the setting " + name, ex); }
        }
    }
}
