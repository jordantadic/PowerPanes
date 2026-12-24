using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Threading;
using Microsoft.Win32;

namespace PowerPanes.Setup
{
    /// <summary>
    /// Puts the add-in in the user's own profile and tells PowerPoint about it, or takes it
    /// out again.
    ///
    /// EVERYTHING IS UNDER HKEY_CURRENT_USER AND %LOCALAPPDATA%. No administrator rights, and
    /// nothing touched for anyone else on the PC. That is what makes PowerPanes installable
    /// on a managed work machine; keep it that way.
    /// </summary>
    internal sealed class Installer
    {
        internal const string AddInProgId = "PowerPanes.AddIn";
        private const string Description = "PowerPoint tools for presenters.";
        private const string AddInsKey = @"Software\Microsoft\Office\PowerPoint\Addins";
        private const string SettingsKey = @"Software\PowerPanes";
        private const string UninstallKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall";
        private const string UninstallName = "PowerPanes";

        /// <summary>
        /// Names this project has used and no longer does. Left behind, each one points at a
        /// class that is not in the DLL any more, or makes PowerPoint load the add-in twice.
        /// NAMES ONLY for the JordanPoint ones and AnimatePane: their CLSIDs are still in use.
        /// </summary>
        private static readonly string[] OldProgIds =
        {
            "PowerPanes.SizePositionPane", "PowerPanes.AnimatePane",
            "JordanPoint.AddIn", "JordanPoint.FormatPane",
            "JordanPoint.SelectionPane", "JordanPoint.SizePositionPane"
        };
        private static readonly string[] OldClsids = { "{8E3A1B52-7C4D-4F09-93B1-5D2A6E8C4417}" };

        private static string Local
        {
            get { return Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData); }
        }

        internal static string Root { get { return Path.Combine(Local, "PowerPanes"); } }
        internal static string Bin { get { return Path.Combine(Root, "bin"); } }
        internal static string InstalledDll { get { return Path.Combine(Bin, Payload.DllName); } }

        /// <summary>A copy of this exe, kept so "Installed apps" in Windows can remove PowerPanes.</summary>
        internal static string InstalledSetup { get { return Path.Combine(Root, "PowerPanes Setup.exe"); } }

        private readonly Payload _payload;

        internal Installer(Payload payload) { _payload = payload; }

        // ---------------- what is there now ----------------

        /// <summary>The version already installed, or null.</summary>
        internal static Version InstalledVersion()
        {
            try { return File.Exists(InstalledDll) ? AssemblyName.GetAssemblyName(InstalledDll).Version : null; }
            catch (Exception ex) { SetupLog.Write("could not read the installed version: " + ex.Message); return null; }
        }

        /// <summary>
        /// PowerPoint holds the add-in's file open for as long as it runs. Only this Windows
        /// session counts: somebody else signed in to the same PC has their own copy.
        /// </summary>
        internal static bool PowerPointIsRunning()
        {
            int session = Process.GetCurrentProcess().SessionId;
            foreach (Process process in Process.GetProcessesByName("POWERPNT"))
                using (process)
                {
                    try { if (process.SessionId == session) return true; }
                    catch (InvalidOperationException) { /* it closed while we looked */ }
                }
            return false;
        }

        // ---------------- installing ----------------

        /// <summary>
        /// Installs, updates or repairs: they are the same thing. FILES FIRST, then the
        /// registry, so a file that cannot be replaced leaves the old version working.
        /// </summary>
        internal void Install()
        {
            SetupLog.Write("installing " + _payload.Version + " over " + (InstalledVersion() ?? (object)"nothing"));

            Directory.CreateDirectory(Bin);
            Replace(InstalledDll, _payload.Dll);
            Replace(Path.Combine(Bin, Payload.PdbName), _payload.Pdb);

            string me = Assembly.GetExecutingAssembly().Location;
            if (!SamePath(me, InstalledSetup)) Replace(InstalledSetup, File.ReadAllBytes(me));

            RemoveOldNames();
            foreach (ComClass one in _payload.Classes) Register(one);

            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(AddInsKey + "\\" + AddInProgId))
            {
                key.SetValue("FriendlyName", "PowerPanes");
                key.SetValue("Description", Description);
                key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);   // load at startup
            }
            ListInWindows();
            SetupLog.Write("installed " + _payload.Version);
        }

        /// <summary>
        /// Writes beside the old file and then swaps, so a full disk or a crash never leaves
        /// half a DLL. The retries are for a virus scanner holding the old one for a moment.
        /// </summary>
        private static void Replace(string path, byte[] content)
        {
            string fresh = path + ".new";
            File.WriteAllBytes(fresh, content);
            for (int attempt = 1; ; attempt++)
            {
                try
                {
                    if (File.Exists(path)) File.Delete(path);
                    File.Move(fresh, path);
                    return;
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    if (attempt < 10) { Thread.Sleep(300); continue; }
                    try { File.Delete(fresh); } catch (IOException) { }
                    throw new IOException("Another program is using " + Path.GetFileName(path)
                                          + ". Close PowerPoint, or restart the PC, and try again.", ex);
                }
            }
        }

        private void Register(ComClass one)
        {
            string version = _payload.Version.ToString();
            string codeBase = new Uri(InstalledDll).AbsoluteUri;
            string mscoree = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows),
                                          @"System32\mscoree.dll");

            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(@"Software\Classes\" + one.ProgId))
            {
                key.SetValue(null, "PowerPanes");
                using (RegistryKey clsid = key.CreateSubKey("CLSID")) clsid.SetValue(null, one.Clsid);
            }

            foreach (RegistryKey hive in Hives())
                using (hive)
                {
                    // Cleared first: every version adds its own numbered subkey, and an old
                    // one would go on naming an assembly that has been replaced.
                    DeleteTree(hive, @"Software\Classes\CLSID", one.Clsid);
                    using (RegistryKey key = hive.CreateSubKey(@"Software\Classes\CLSID\" + one.Clsid))
                    {
                        key.SetValue(null, one.Class);
                        foreach (string path in new[] { "InprocServer32", @"InprocServer32\" + version })
                            using (RegistryKey server = key.CreateSubKey(path))
                            {
                                server.SetValue(null, mscoree);
                                server.SetValue("ThreadingModel", "Both");
                                server.SetValue("Class", one.Class);
                                server.SetValue("Assembly", _payload.AssemblyName);
                                server.SetValue("RuntimeVersion", "v4.0.30319");
                                server.SetValue("CodeBase", codeBase);
                            }
                        SetDefault(key, "ProgId", one.ProgId);
                        // "This is a .NET class", which is what regasm writes too.
                        Touch(key, @"Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}");

                        if (!one.IsControl) continue;
                        // What Office needs before it will host a pane. Without these it fails
                        // with a class-not-registered error that names nothing.
                        Touch(key, "Control");
                        Touch(key, @"Implemented Categories\{40FC6ED5-2438-11CF-A3DB-080036F12502}");
                        SetDefault(key, "MiscStatus", "0");
                        SetDefault(key, @"MiscStatus\1", "131473");
                        SetDefault(key, "Version", "1.0");
                    }
                }
        }

        /// <summary>
        /// BOTH HALVES OF THE REGISTRY, FOR BOTH KINDS OF OFFICE. Windows keeps a separate
        /// CLSID list for 32-bit programs, and 32-bit PowerPoint reads only that one. The
        /// 0.1.0 script wrote the 64-bit half alone, so on 32-bit Office the add-in was
        /// installed perfectly and could never load.
        /// </summary>
        private static IEnumerable<RegistryKey> Hives()
        {
            if (Environment.Is64BitOperatingSystem)
                yield return RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64);
            yield return RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry32);
        }

        /// <summary>The entry in Windows' own list of installed apps, which is how people expect to remove things.</summary>
        private void ListInWindows()
        {
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(UninstallKey + "\\" + UninstallName))
            {
                key.SetValue("DisplayName", "PowerPanes");
                key.SetValue("DisplayVersion", _payload.Version.ToString(3));
                key.SetValue("Publisher", "Jordan Tadic");
                key.SetValue("DisplayIcon", InstalledSetup);
                key.SetValue("InstallLocation", Root);
                key.SetValue("UninstallString", "\"" + InstalledSetup + "\" /uninstall");
                key.SetValue("QuietUninstallString", "\"" + InstalledSetup + "\" /uninstall /quiet");
                key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                key.SetValue("EstimatedSize", (int)((_payload.Dll.Length + _payload.Pdb.Length
                             + new FileInfo(InstalledSetup).Length) / 1024), RegistryValueKind.DWord);
            }
        }

        // ---------------- removing ----------------

        /// <summary>Takes out everything Install wrote, and the user's PowerPanes settings.</summary>
        internal void Uninstall()
        {
            SetupLog.Write("removing " + (InstalledVersion() ?? (object)"what is left"));

            DeleteTree(Registry.CurrentUser, AddInsKey, AddInProgId);
            RemoveOldNames();
            foreach (ComClass one in _payload.Classes)
            {
                DeleteTree(Registry.CurrentUser, @"Software\Classes", one.ProgId);
                foreach (RegistryKey hive in Hives())
                    using (hive) DeleteTree(hive, @"Software\Classes\CLSID", one.Clsid);
            }
            DeleteTree(Registry.CurrentUser, "Software", "PowerPanes");
            DeleteTree(Registry.CurrentUser, "Software", "JordanPoint");
            DeleteTree(Registry.CurrentUser, UninstallKey, UninstallName);

            // The logs stay: they are what somebody is asked for when removing it was the
            // answer to a problem.
            DeleteFolder(Bin);
            DeleteFolder(Path.Combine(Root, "updates"));
            try { if (File.Exists(InstalledSetup)) File.Delete(InstalledSetup); }
            catch (Exception ex) { SetupLog.Write("left " + InstalledSetup + ": " + ex.Message); }
            SetupLog.Write("removed");
        }

        private static void RemoveOldNames()
        {
            foreach (string old in OldProgIds)
            {
                DeleteTree(Registry.CurrentUser, @"Software\Classes", old);
                DeleteTree(Registry.CurrentUser, AddInsKey, old);
            }
            foreach (string old in OldClsids)
                foreach (RegistryKey hive in Hives())
                    using (hive) DeleteTree(hive, @"Software\Classes\CLSID", old);
            DeleteFolder(Path.Combine(Local, "JordanPoint"));
        }

        /// <summary>
        /// Deletes one named key under a parent.
        ///
        /// THE NAME IS CHECKED BECAUSE A BLANK ONE WIDENS THE TARGET INSTEAD OF FAILING:
        /// "Classes\CLSID\" plus nothing is every COM class this user has.
        /// </summary>
        private static void DeleteTree(RegistryKey hive, string parent, string name)
        {
            if (string.IsNullOrWhiteSpace(name) || name.Contains("\\"))
                throw new ArgumentException("refusing to delete a key without a proper name");
            using (RegistryKey key = hive.OpenSubKey(parent, true))
                if (key != null) key.DeleteSubKeyTree(name, false);
        }

        private static void DeleteFolder(string path)
        {
            try { if (Directory.Exists(path)) Directory.Delete(path, true); }
            catch (Exception ex) { SetupLog.Write("left " + path + ": " + ex.Message); }
        }

        private static void Touch(RegistryKey key, string path) { key.CreateSubKey(path).Dispose(); }

        private static void SetDefault(RegistryKey key, string path, string value)
        {
            using (RegistryKey sub = key.CreateSubKey(path)) sub.SetValue(null, value);
        }

        internal static bool SamePath(string a, string b)
        {
            return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase);
        }
    }

    /// <summary>%LOCALAPPDATA%\PowerPanes\setup.log, beside the add-in's own log.</summary>
    internal static class SetupLog
    {
        internal static string File_ { get { return Path.Combine(Installer.Root, "setup.log"); } }

        internal static void Write(string message)
        {
            try
            {
                Directory.CreateDirectory(Installer.Root);
                File.AppendAllText(File_, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + message
                                          + Environment.NewLine);
            }
            catch { /* logging must never be the reason an install fails */ }
        }
    }
}
