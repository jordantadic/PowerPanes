using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;

namespace PowerPanes.Setup
{
    /// <summary>
    /// PowerPanes Setup.
    ///
    ///   (nothing)     the window: install, update or remove
    ///   /update       started by the add-in: waits for PowerPoint to close, then installs
    ///   /uninstall    started by Windows' "Installed apps"
    ///   /quiet        no window; the exit code is the answer. With or without /uninstall
    ///
    /// Exit codes: 0 done, 1 failed (see setup.log), 2 PowerPoint is running, 3 canceled.
    /// </summary>
    internal static class Program
    {
        internal const int Done = 0, Failed = 1, PowerPointOpen = 2, Canceled = 3;

        [STAThread]
        private static int Main(string[] args)
        {
            bool uninstall = Has(args, "/uninstall"), quiet = Has(args, "/quiet"), update = Has(args, "/update");
            try
            {
                // An exe cannot delete itself while it runs, so the installed copy hands the
                // job to one in the temp folder and leaves.
                if (uninstall && Installer.SamePath(Assembly.GetExecutingAssembly().Location, Installer.InstalledSetup))
                {
                    string copy = Path.Combine(Path.GetTempPath(), "PowerPanes Setup.exe");
                    File.Copy(Installer.InstalledSetup, copy, true);
                    Process.Start(new ProcessStartInfo(copy, string.Join(" ", args)) { UseShellExecute = false });
                    return Done;
                }

                bool first;
                using (var one = new Mutex(true, @"Local\PowerPanes.Setup", out first))
                {
                    // The copy that handed over may still be closing, so give it a moment.
                    if (!first)
                    {
                        try { first = one.WaitOne(3000); }
                        catch (AbandonedMutexException) { first = true; }
                    }
                    if (!first)
                    {
                        if (!quiet) MessageBox.Show("PowerPanes Setup is already open.", "PowerPanes Setup");
                        return Failed;
                    }
                    var installer = new Payload();
                    int result = quiet ? Quiet(new Installer(installer), uninstall)
                                       : Window(installer, uninstall, update);
                    one.ReleaseMutex();
                    return result;
                }
            }
            catch (Exception ex)
            {
                SetupLog.Write("FAILED: " + ex);
                if (!quiet)
                    MessageBox.Show("PowerPanes Setup could not start." + Environment.NewLine + Environment.NewLine
                                    + ex.Message, "PowerPanes Setup", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return Failed;
            }
        }

        private static int Quiet(Installer installer, bool uninstall)
        {
            if (Installer.PowerPointIsRunning())
            {
                SetupLog.Write("PowerPoint is running, so nothing was changed");
                return PowerPointOpen;
            }
            if (uninstall) installer.Uninstall(); else installer.Install();
            return Done;
        }

        private static int Window(Payload payload, bool uninstall, bool update)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            using (var window = new SetupWindow(payload, uninstall, update))
            {
                Application.Run(window);
                return window.Result;
            }
        }

        private static bool Has(string[] args, string name)
        {
            return Array.Exists(args, a => string.Equals(a, name, StringComparison.OrdinalIgnoreCase));
        }
    }
}
