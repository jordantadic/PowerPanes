using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace PowerPanes.Setup
{
    /// <summary>
    /// The installer's one window: a sentence saying where things stand, and at most two
    /// buttons.
    ///
    /// IT NEVER CLOSES POWERPOINT. There may be an unsaved deck in it. The window says to
    /// close it, watches, and carries on by itself the moment it has gone.
    /// </summary>
    internal sealed class SetupWindow : Form
    {
        private static readonly Color Teal = Color.FromArgb(0x00, 0x70, 0x8C);
        private static readonly Color Navy = Color.FromArgb(0x14, 0x21, 0x2B);

        private readonly Installer _installer;
        private readonly Version _mine;
        private readonly Label _title = new Label();
        private readonly Label _body = new Label();
        private readonly LinkLabel _remove = new LinkLabel();
        private readonly ProgressBar _busy = new ProgressBar();
        private readonly Button _go = new Button();
        private readonly Button _no = new Button();
        private readonly Timer _watch = new Timer { Interval = 500 };
        private readonly float _scale;

        private bool _removing;
        private bool _working;
        private Action _onGo;

        /// <summary>The process exit code; see <see cref="Program"/>.</summary>
        internal int Result { get; private set; }

        internal SetupWindow(Payload payload, bool uninstall, bool update)
        {
            _installer = new Installer(payload);
            _mine = payload.Version;
            Result = Program.Canceled;

            using (Graphics g = CreateGraphics()) _scale = g.DpiX / 96f;
            Text = "PowerPanes Setup";
            Icon = Icon.ExtractAssociatedIcon(Assembly.GetExecutingAssembly().Location);
            Font = new Font("Segoe UI", 9.75f);
            BackColor = Color.White;
            ForeColor = Navy;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(S(460), S(316));
            Build();

            _watch.Tick += delegate
            {
                if (Installer.PowerPointIsRunning()) return;
                _watch.Stop();
                Work();
            };

            if (uninstall) AskToRemove();
            else if (update) Start(false);
            else Welcome();
        }

        private int S(int pixels) { return (int)Math.Round(pixels * _scale); }

        private void Build()
        {
            var logo = new PictureBox
            {
                Image = Image.FromStream(new MemoryStream(Payload.Resource("logo.png"))),
                SizeMode = PictureBoxSizeMode.Zoom,
                Bounds = new Rectangle(S(28), S(24), S(250), S(54))
            };
            _title.SetBounds(S(28), S(98), S(404), S(30));
            _title.Font = new Font("Segoe UI Semibold", 13f);
            _body.SetBounds(S(29), S(130), S(404), S(104));
            _busy.SetBounds(S(30), S(238), S(400), S(6));
            _busy.Style = ProgressBarStyle.Marquee;

            _remove.Text = "Remove PowerPanes";
            _remove.SetBounds(S(27), S(271), S(150), S(24));
            _remove.LinkColor = _remove.ActiveLinkColor = Teal;
            _remove.LinkClicked += delegate { AskToRemove(); };

            Dress(_go, S(302), Teal, Color.White);
            Dress(_no, S(162), Color.White, Navy);
            _go.Click += delegate { if (_onGo != null) _onGo(); };
            _no.Click += delegate { Close(); };
            AcceptButton = _go;
            CancelButton = _no;
            Controls.AddRange(new Control[] { logo, _title, _body, _busy, _remove, _go, _no });
        }

        private void Dress(Button button, int left, Color fill, Color ink)
        {
            button.SetBounds(left, S(264), S(130), S(34));
            button.FlatStyle = FlatStyle.Flat;
            button.FlatAppearance.BorderColor = fill == Color.White ? Color.FromArgb(0xB8, 0xC2, 0xC8) : fill;
            button.BackColor = fill;
            button.ForeColor = ink;
        }

        /// <summary>Everything the window can say goes through here, so no state leaves a stray button behind.</summary>
        private void Say(string title, string body, string go, Action onGo, string no, bool busy)
        {
            _title.Text = title;
            _body.Text = body;
            _busy.Visible = busy;
            _go.Visible = go != null;
            _go.Text = go ?? string.Empty;
            _onGo = onGo;
            _no.Visible = no != null;
            _no.Text = no ?? string.Empty;
            // One button on its own belongs in the corner, whichever one it is.
            _no.Left = go == null ? S(302) : S(162);
            _remove.Visible = false;
        }

        private void Welcome()
        {
            Version there = Installer.InstalledVersion();
            string mine = _mine.ToString(3);

            if (there == null)
                Say("Install PowerPanes " + mine,
                    "Four panes and a ribbon tab for PowerPoint. It installs for you only, inside your own"
                    + " Windows profile, and needs no administrator.",
                    "Install", () => Start(false), "Cancel", false);
            else if (there < _mine)
                Say("Update to PowerPanes " + mine,
                    "You have " + there.ToString(3) + ". Your settings are kept.",
                    "Update", () => Start(false), "Cancel", false);
            else if (there == _mine)
                Say("PowerPanes " + mine + " is installed",
                    "Installing it again replaces its files and turns it back on if PowerPoint has"
                    + " switched it off. Your settings are kept.",
                    "Install again", () => Start(false), "Cancel", false);
            else
                Say("You have a newer version",
                    "PowerPanes " + there.ToString(3) + " is installed, and this is the installer for "
                    + mine + ".",
                    "Go back to " + mine, () => Start(false), "Cancel", false);
            _remove.Visible = there != null;
        }

        private void AskToRemove()
        {
            Say("Remove PowerPanes?",
                "This removes the add-in and its settings. Your presentations are not touched.",
                "Remove", () => Start(true), "Cancel", false);
        }

        private void Start(bool removing)
        {
            _removing = removing;
            if (!Installer.PowerPointIsRunning()) { Work(); return; }

            Say("Close PowerPoint to continue",
                "Save your work and close PowerPoint. " + (removing ? "PowerPanes is removed" : "PowerPanes " + _mine.ToString(3) + " installs")
                + " by itself as soon as it has closed." + Environment.NewLine + Environment.NewLine
                + "No PowerPoint window open? It can take a few seconds to finish closing.",
                null, null, "Cancel", true);
            _watch.Start();
        }

        private void Work()
        {
            _working = true;
            Say(_removing ? "Removing PowerPanes" : "Installing PowerPanes " + _mine.ToString(3),
                "This takes a moment.", null, null, null, true);
            Task.Run(() => { if (_removing) _installer.Uninstall(); else _installer.Install(); })
                .ContinueWith(Finished, TaskScheduler.FromCurrentSynchronizationContext());
        }

        private void Finished(Task task)
        {
            _working = false;
            if (task.IsFaulted)
            {
                Exception ex = task.Exception.GetBaseException();
                SetupLog.Write("FAILED: " + ex);
                Result = Program.Failed;
                Say(_removing ? "PowerPanes was not removed" : "PowerPanes was not installed",
                    ex.Message + Environment.NewLine + Environment.NewLine + "Details: " + SetupLog.File_,
                    "Try again", () => Start(_removing), "Close", false);
                return;
            }
            Result = Program.Done;
            if (_removing)
                Say("PowerPanes is removed", "Its tab is gone the next time PowerPoint starts.",
                    null, null, "Close", false);
            else
                Say("PowerPanes " + _mine.ToString(3) + " is installed",
                    "Open a presentation in PowerPoint and look for the PowerPanes tab.",
                    "Open PowerPoint", OpenPowerPoint, "Close", false);
        }

        private void OpenPowerPoint()
        {
            try { Process.Start(new ProcessStartInfo("powerpnt.exe") { UseShellExecute = true }); }
            catch (Exception ex) { SetupLog.Write("could not open PowerPoint: " + ex.Message); }
            Close();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            // Half an install is worse than waiting a second for a whole one.
            if (_working && e.CloseReason == CloseReason.UserClosing) e.Cancel = true;
            base.OnFormClosing(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) _watch.Dispose();
            base.Dispose(disposing);
        }
    }
}
