using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PowerPanes.AddIn.Panes;

namespace PowerPanes.AddIn.Roadmap
{
    /// <summary>
    /// Where the outline is typed and the backdrops are chosen.
    ///
    /// ## A DIALOG, NOT ROWS IN THE PANE
    ///
    /// Every other PowerPanes control is a number or a button and fits in a 330px column.
    /// An outline is neither: it is a paragraph somebody pastes, usually out of an email or
    /// a page of notes, and a multi-line box squeezed into the pane would be a five-line
    /// window onto a forty-line list.
    ///
    /// ## THE PICTURES ARE A DRAWN STRIP, NOT A ListView
    ///
    /// They were a ListView in icon view, and reordering it did not work across four rounds
    /// of fixing. Measured at the end: reordering `Items` in an icon view changes the
    /// COLLECTION and leaves every icon where it was drawn. See
    /// <see cref="PictureStrip"/>, which owns its own layout and therefore cannot have that
    /// problem.
    ///
    /// ## The count is the confirmation
    ///
    /// Nothing here asks "are you sure". The line under the box says how many sections and
    /// how many slides are about to be made, and it updates as you type -- so the moment a
    /// pasted document turns into 180 sections, it says 180 before anything is built.
    /// </summary>
    internal class RoadmapDialog : Form
    {
        private const int Margin_ = 14;
        private const int ThumbW = 96;
        private const int ThumbH = 54;        // 16:9, which is what a backdrop ends up as

        private readonly PaneTheme _theme;
        private readonly Label _help;
        private readonly TextBox _outline;
        private readonly Label _summary;
        private readonly Label _picturesLabel;
        private readonly PictureStrip _strip;
        private readonly Button _add;
        private readonly Button _remove;
        private readonly Button _left;
        private readonly Button _right;
        private readonly Button _build;
        private readonly Button _cancel;

        internal List<Section> Sections { get; private set; }
        internal List<string> Images { get; private set; }

        internal RoadmapDialog(PaneTheme theme)
        {
            _theme = theme ?? new PaneTheme();
            Sections = new List<Section>();
            Images = new List<string>();

            Text = "PowerPanes - PowerPath";
            FormBorderStyle = FormBorderStyle.Sizable;
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false;
            MaximizeBox = true;
            ShowInTaskbar = false;
            ClientSize = new Size(620, 552);
            MinimumSize = new Size(520, 460);
            BackColor = _theme.Background;
            ForeColor = _theme.Text;
            Font = new Font("Segoe UI", 9f);

            _help = new Label
            {
                AutoSize = false,
                ForeColor = _theme.Muted,
                Text = "One section per line.   -  opening bullet     =  closing bullet"
                       + "\r\nLeave the bullets out and PowerPath writes placeholders you can Ctrl+H."
            };
            Controls.Add(_help);

            _outline = new TextBox
            {
                Multiline = true,
                AcceptsTab = false,
                ScrollBars = ScrollBars.Vertical,
                BackColor = _theme.FieldBack,
                ForeColor = _theme.Text,
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Consolas", 10f),
                Text = Outline.Sample
            };
            _outline.TextChanged += delegate { Recount(); };
            Controls.Add(_outline);

            _summary = new Label { AutoSize = false, ForeColor = _theme.Accent };
            Controls.Add(_summary);

            _picturesLabel = new Label
            {
                AutoSize = false,
                ForeColor = _theme.Muted,
                Text = "Backdrops (optional) - one per section, in this order."
                       + "  Drag to reorder, or use the arrows."
            };
            Controls.Add(_picturesLabel);

            _strip = new PictureStrip(_theme);
            _strip.Changed += delegate { Recount(); };
            Controls.Add(_strip);

            _add = NewButton("Add pictures...");
            _add.Click += delegate { AddPictures(); };

            _remove = NewButton("Remove");
            _remove.Enabled = false;
            _remove.Click += delegate { _strip.TakeOut(); };

            _left = NewButton("◀");
            _left.Enabled = false;
            _left.Click += delegate { _strip.Shift(-1); _strip.Focus(); };

            _right = NewButton("▶");
            _right.Enabled = false;
            _right.Click += delegate { _strip.Shift(1); _strip.Focus(); };

            _build = NewButton("Build");
            _build.DialogResult = DialogResult.OK;
            _build.Click += delegate { Collect(); };

            _cancel = NewButton("Cancel");
            _cancel.DialogResult = DialogResult.Cancel;

            AcceptButton = null;    // Enter belongs to the outline box, not to Build
            CancelButton = _cancel;

            Recount();
            Relayout();
        }

        /// <summary>
        /// A button that follows the theme.
        ///
        /// `FlatStyle.System` hands the whole thing to the common control, and a
        /// common-control button IGNORES BackColor -- which is why four bright buttons once
        /// sat on a dark dialog. `FlatStyle.Flat` is drawn by WinForms, so the colors are
        /// ours and the border and hover shades have to be stated.
        /// </summary>
        private Button NewButton(string text)
        {
            bool dark = _theme.Background.GetBrightness() < 0.5;
            var button = new Button
            {
                Text = text,
                FlatStyle = dark ? FlatStyle.Flat : FlatStyle.System,
                UseVisualStyleBackColor = !dark
            };
            if (dark)
            {
                button.BackColor = _theme.FieldBack;
                button.ForeColor = _theme.Text;
                button.FlatAppearance.BorderColor = _theme.FieldBorder;
                button.FlatAppearance.MouseOverBackColor = _theme.FieldBorder;
                button.FlatAppearance.MouseDownBackColor = _theme.FieldBorderHot;
            }
            Controls.Add(button);
            return button;
        }

        // ------------------------------------------------------------------ dark mode

        [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)]
        private static extern int SetWindowTheme(IntPtr window, string application, string id);

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr window, int attribute,
                                                        ref int value, int size);

        /// <summary>
        /// DWMWA_USE_IMMERSIVE_DARK_MODE: 19 on the first Windows 10 builds that had it and
        /// 20 from 20H1 on. Asking for the wrong one returns a failure code, so both are
        /// tried and neither is checked.
        /// </summary>
        private const int DarkTitleBar = 20;
        private const int DarkTitleBarOld = 19;

        private void ApplyDarkChrome()
        {
            if (_theme.Background.GetBrightness() >= 0.5) return;
            try
            {
                // Setting BackColor darkens the CLIENT area and leaves the scroll bar
                // painted by the system in its light colors. DarkMode_Explorer is the class
                // that repaints it; DarkMode_CFD, which was tried first, is for a combo
                // field and does nothing to a multiline box.
                SetWindowTheme(Handle, "DarkMode_Explorer", null);
                SetWindowTheme(_outline.Handle, "DarkMode_Explorer", null);

                int on = 1;
                if (DwmSetWindowAttribute(Handle, DarkTitleBar, ref on, sizeof(int)) != 0)
                    DwmSetWindowAttribute(Handle, DarkTitleBarOld, ref on, sizeof(int));
            }
            catch (Exception ex) { Log.Error("asking for dark window chrome", ex); }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            ApplyDarkChrome();
        }

        /// <summary>
        /// AND AGAIN ONCE IT IS ON SCREEN. A scroll bar is non-client: it is created and
        /// first painted when the window is shown, so a theme asked for in OnHandleCreated
        /// gets painted over. Twice is the difference between a dark bar and a dark bar
        /// with light arrows on it.
        /// </summary>
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            ApplyDarkChrome();
            _outline.Invalidate(true);
        }

        // ------------------------------------------------------------------ layout

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            Relayout();
        }

        private void Relayout()
        {
            if (_help == null || _cancel == null) return;      // still in the constructor

            int w = ClientSize.Width, h = ClientSize.Height;
            int inner = Math.Max(120, w - 2 * Margin_);
            int helpH = 34, summaryH = 18, labelH = 16, buttonH = 26, actionH = 28;
            int stripH = _strip.Height;

            // The strip is a fixed height now, so the outline simply takes what is left --
            // which is the whole reason a single row is easier to live with than a grid.
            int fixedHeight = Margin_ + helpH + 6 + summaryH + 8 + labelH + 4 + stripH
                              + 8 + buttonH + 10 + actionH + Margin_;
            int outlineH = Math.Max(90, h - fixedHeight);

            int y = Margin_;
            _help.SetBounds(Margin_, y, inner, helpH); y += helpH;
            _outline.SetBounds(Margin_, y, inner, outlineH); y += outlineH + 6;
            _summary.SetBounds(Margin_, y, inner, summaryH); y += summaryH + 8;
            _picturesLabel.SetBounds(Margin_, y, inner, labelH); y += labelH + 4;
            _strip.SetBounds(Margin_, y, inner, stripH); y += stripH + 8;

            _add.SetBounds(Margin_, y, 110, buttonH);
            _remove.SetBounds(Margin_ + 116, y, 80, buttonH);
            _left.SetBounds(Margin_ + 204, y, 34, buttonH);
            _right.SetBounds(Margin_ + 242, y, 34, buttonH);

            int actionY = h - Margin_ - actionH;
            _cancel.SetBounds(w - Margin_ - 84, actionY, 84, actionH);
            _build.SetBounds(w - Margin_ - 84 - 6 - 90, actionY, 90, actionH);
        }

        // ------------------------------------------------------------------ pictures

        private void AddPictures()
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "Pick backdrop pictures";
                dialog.Multiselect = true;
                dialog.Filter = "Pictures|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff|All files|*.*";
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                foreach (string path in dialog.FileNames) _strip.Append(path, Thumbnail(path));
            }
            _strip.Focus();
        }

        /// <summary>
        /// A 16:9 thumbnail, letterboxed rather than stretched -- it stands in for a
        /// backdrop that WILL be cropped to 16:9, so showing it squashed would misrepresent
        /// the slide. Returns null for anything that will not open, and says so in the log
        /// rather than stopping.
        /// </summary>
        private Image Thumbnail(string path)
        {
            try
            {
                using (var source = new Bitmap(path))
                {
                    var thumb = new Bitmap(ThumbW, ThumbH);
                    using (Graphics g = Graphics.FromImage(thumb))
                    {
                        g.Clear(_theme.FieldBack);
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        double scale = Math.Min((double)ThumbW / source.Width,
                                                (double)ThumbH / source.Height);
                        int tw = Math.Max(1, (int)(source.Width * scale));
                        int th = Math.Max(1, (int)(source.Height * scale));
                        g.DrawImage(source, (ThumbW - tw) / 2, (ThumbH - th) / 2, tw, th);
                    }
                    return thumb;
                }
            }
            catch (Exception ex)
            {
                Log.Error("reading the picture " + Path.GetFileName(path), ex);
                return null;
            }
        }

        // ------------------------------------------------------------------ the count

        private void Recount()
        {
            List<Section> sections = Outline.Parse(_outline.Text);
            int pictures = _strip.Count;

            _remove.Enabled = _strip.HasPick;
            _left.Enabled = _strip.HasPick;
            _right.Enabled = _strip.HasPick;

            if (sections.Count == 0)
            {
                _summary.Text = "Nothing to build yet - type a section name.";
                _build.Enabled = false;
                return;
            }

            string text = sections.Count + " section(s), " + Outline.SlideCount(sections.Count)
                          + " slides";
            if (pictures > 0)
            {
                text += ", " + pictures + " picture(s)";
                if (pictures < sections.Count)
                    text += " - the last " + (sections.Count - pictures)
                            + " section(s) get no backdrop";
                else if (pictures > sections.Count)
                    text += " - " + (pictures - sections.Count) + " spare";
            }
            _summary.Text = text;
            _build.Enabled = true;
        }

        private void Collect()
        {
            Sections = Outline.Parse(_outline.Text);
            Images = _strip.Paths;
        }
    }
}
