using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows.Forms;
using PowerPanes.AddIn.Panes;

namespace PowerPanes.AddIn
{
    /// <summary>
    /// Notices a new version, says so quietly, and hands over to the installer when asked.
    ///
    /// NOTHING IS DOWNLOADED UNTIL SOMEBODY SAYS YES, AND POWERPOINT IS NEVER CLOSED FOR
    /// THEM. The daily look only changes a label and turns the panes button orange. This is
    /// an add-in for presenters, so the worst possible moment to interrupt is also a likely
    /// one.
    ///
    /// THE INSTALLER DOES THE INSTALLING, not this class: PowerPoint holds the add-in's own
    /// file open for as long as it runs, so the add-in cannot replace itself. The installer
    /// is started, waits for PowerPoint to close, and carries on.
    ///
    /// Everything except the download itself runs on PowerPoint's own thread.
    /// </summary>
    internal sealed class Updates : IDisposable
    {
        internal const string IdleLabel = "Check for updates";
        private const int HoursBetweenLooks = 24;

        private static Updates _current;

        private readonly object _application;
        private readonly Action _changed;
        private readonly Control _here = new Control();
        private readonly Timer _timer = new Timer();
        private Release _ready;
        private string _busy;

        /// <summary>The installer once it has been started. It outlives PowerPoint.</summary>
        private Process _setup;

        internal Updates(object application, Action changed)
        {
            _application = application;
            _changed = changed;
            // A window handle made here is what brings an answer back to this thread.
            IntPtr handle = _here.Handle;

            // Not during startup, which is slow enough, and then hourly: PowerPoint is often
            // left open for days, so "once a day" cannot mean "once per start".
            _timer.Interval = 30 * 1000;
            _timer.Tick += delegate { _timer.Interval = 60 * 60 * 1000; LookIfDue(); };
            _timer.Start();
            _current = this;
        }

        private static string Folder { get { return Path.Combine(Log.Directory, "updates"); } }

        private static Version Mine
        {
            get { return UpdateFeed.ThreeParts(Assembly.GetExecutingAssembly().GetName().Version); }
        }

        internal string Label
        {
            get { return _busy ?? (_ready != null ? "Update to " + _ready.Version : IdleLabel); }
        }

        /// <summary>"Update to 0.3.0" while one is waiting, or null. For the menu in every pane.</summary>
        internal static string Waiting
        {
            get { return _current != null && _current._ready != null ? _current.Label : null; }
        }

        internal static void PressWaiting()
        {
            try { if (_current != null) _current.Pressed(); }
            catch (Exception ex) { Log.Error("updating from a pane", ex); }
        }

        /// <summary>The button: looks for an update, or offers the one already found.</summary>
        internal void Pressed()
        {
            if (_busy != null) return;
            if (_ready != null) Offer(); else Look(true);
        }

        // ---------------- looking ----------------

        private void LookIfDue()
        {
            // The installer cannot delete the file it is running from, so the add-in clears
            // it away at the next start.
            if (_ready == null && _busy == null)
                try { if (Directory.Exists(Folder)) Directory.Delete(Folder, true); }
                catch (Exception ex) { Log.Write("left the old update: " + ex.Message); }

            if (_busy != null || _ready != null || !Settings.Read(Settings.CheckForUpdates, true)) return;
            int since = Hours() - Settings.ReadInt(Settings.LastUpdateCheck, 0);
            Version latest;
            bool behind = Version.TryParse(Settings.ReadText(Settings.LatestVersion), out latest) && latest > Mine;
            if (!behind && since >= 0 && since < HoursBetweenLooks) return;
            Look(false);
        }

        private static int Hours()
        {
            return (int)(DateTime.UtcNow - new DateTime(1970, 1, 1)).TotalHours;
        }

        private void Look(bool asked)
        {
            string address = Settings.ReadText(Settings.UpdateFeedOverride);
            if (string.IsNullOrEmpty(address)) address = UpdateFeed.Address;

            Run("Checking...", () => UpdateFeed.Read(address, UpdateFeed.PublicKey()), delegate (Release release)
            {
                // Only an answer counts as today's look. A laptop that was offline at nine
                // tries again within the hour.
                Settings.WriteInt(Settings.LastUpdateCheck, Hours());
                Settings.WriteText(Settings.LatestVersion, release.Version.ToString());
                bool newer = release.Version > Mine;
                Log.Write("updates: this is " + Mine + ", the latest is " + release.Version);
                if (newer) _ready = release;
                _changed();
                if (!asked) return;
                if (newer) Offer();
                else Tell("You have the latest version, " + Mine + ".", MessageBoxIcon.Information);
            },
            delegate (Exception ex)
            {
                Log.Write("updates: could not check: " + ex.Message);
                if (asked) Tell("Could not check for updates." + Gap + Reason(ex), MessageBoxIcon.Warning);
            });
        }

        // ---------------- updating ----------------

        private void Offer()
        {
            if (_setup != null && !_setup.HasExited)
            {
                Tell("The update is ready and installs as soon as you close PowerPoint.", MessageBoxIcon.Information);
                return;
            }
            Release release = _ready;
            string question = "PowerPanes " + release.Version + " is available. You have " + Mine + "."
                              + (string.IsNullOrWhiteSpace(release.Notes) ? string.Empty : Gap + release.Notes.Trim())
                              + Gap + "Download it now? It installs after you close PowerPoint, so you can finish"
                              + " what you are doing first.";
            if (MessageBox.Show(Host.Owner(_application), question, "PowerPanes", MessageBoxButtons.OKCancel,
                                MessageBoxIcon.Information) != DialogResult.OK) return;

            Run("Downloading...", () => UpdateFeed.Download(release, Folder), delegate (string setup)
            {
                Log.Write("updates: starting " + setup);
                _setup = Process.Start(new ProcessStartInfo(setup, "/update") { UseShellExecute = false });
            },
            delegate (Exception ex)
            {
                Log.Error("updating to " + release.Version, ex);
                Tell("The update was not installed. Nothing has changed." + Gap + Reason(ex), MessageBoxIcon.Warning);
            });
        }

        // ---------------- the plumbing ----------------

        /// <summary>
        /// Does the slow part on another thread and comes back to this one for the rest. A
        /// failure in either half goes to <paramref name="failed"/>, never into PowerPoint.
        /// </summary>
        private void Run<T>(string label, Func<T> work, Action<T> then, Action<Exception> failed)
        {
            _busy = label;
            _changed();
            Task.Run(work).ContinueWith(delegate (Task<T> task)
            {
                try
                {
                    _here.BeginInvoke((Action)delegate
                    {
                        try
                        {
                            _busy = null;
                            _changed();
                            if (task.IsFaulted) failed(task.Exception.GetBaseException());
                            else
                                try { then(task.Result); }
                                catch (Exception ex) { failed(ex); }
                        }
                        catch (Exception ex) { Log.Error("finishing \"" + label + "\"", ex); }
                    });
                }
                catch (InvalidOperationException) { /* PowerPoint closed while it was running */ }
            });
        }

        private static readonly string Gap = Environment.NewLine + Environment.NewLine;

        private static string Reason(Exception ex)
        {
            return ex is WebException ? "The update site could not be reached. Check your connection and try again."
                                      : ex.Message;
        }

        private void Tell(string message, MessageBoxIcon icon)
        {
            MessageBox.Show(Host.Owner(_application), message, "PowerPanes", MessageBoxButtons.OK, icon);
        }

        public void Dispose()
        {
            if (_current == this) _current = null;
            _timer.Dispose();
            _here.Dispose();
        }
    }
}
