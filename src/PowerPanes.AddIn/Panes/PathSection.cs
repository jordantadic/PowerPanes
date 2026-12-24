using System;
using System.Drawing;
using System.Windows.Forms;
using PowerPanes.AddIn.Roadmap;
using PowerPanes.AddIn.VideoSegments;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// PowerPath: build a roadmap deck, then lay out its Section Zoom tiles.
    ///
    /// ## TWO PRESSES, AND THE SPLIT IS NOT A CHOICE
    ///
    /// A Section Zoom tile cannot be created from code. Measured 2026-12-01: `Shapes` has
    /// no `AddZoom`, `AddSectionZoom`, `AddSlideZoom`, `AddSummaryZoom` or
    /// `AddZoomObject`, and a tile reports `Shape.Type = -2` -- PowerPoint will show the
    /// object model one and will not let it make one. `Duplicate()` keeps a tile a zoom
    /// but pointing at the SAME section, because the target id is in XML COM cannot reach.
    ///
    /// So the middle step belongs to PowerPoint: build, insert the Zooms, arrange. The
    /// owner chose this over having PowerPath rewrite the saved .pptx itself -- one click
    /// of his, Microsoft's code makes the fragile part, and nothing here can damage a file.
    ///
    /// THE MIDDLE BUTTON IS A SHORTCUT TO POWERPOINT'S OWN COMMAND, not a fourth thing
    /// PowerPanes does. `Mso.SectionZoom` raises the same dialog the ribbon does, so the
    /// three presses read as one flow instead of sending somebody off to another tab and
    /// hoping they come back. It grays itself out using PowerPoint's own answer about
    /// whether the command applies -- which, usefully, is "no" until the deck has
    /// sections.
    /// </summary>
    internal class PathSection : LabeledSection
    {
        private const int BuildItem = 0;
        private const int ZoomItem = 1;
        private const int TilesItem = 2;

        private readonly TileStrip _actions;
        private readonly IconStrip _progress;
        private readonly IconStrip _clear;
        private readonly LoudTip _loud;
        private ShapeContext _context = ShapeContext.Empty();

        internal PathSection(PaneTheme theme) : base(theme)
        {
            _loud = new LoudTip(theme);
            _actions = new TileStrip(theme);
            _actions.SetItems(Tip,
                Icon.Roadmap, "Build a roadmap", Tips.Write("Build a roadmap",
                    "Asks for an outline, then builds a Roadmap slide and four slides for"
                    + " each section: a title, an opening list, a video slide, and a closing"
                    + " list.",
                    "Each section becomes a real PowerPoint section, named after it, which"
                    + " is what the Zoom tiles point at.",
                    "The new slides go in after the one you are on, and the whole build is"
                    + " one Ctrl+Z."),
                // "Insert Zooms", not "Insert Section Zooms": three tiles in a 330px pane leave
                // about 97px each, and the longer label lost its last word rather than
                // wrapping to the second line it had. The TOOLTIP still says it in full.
                Icon.ZoomInsert, "Insert Zooms", Tips.Write("Insert Section Zooms",
                    "Opens PowerPoint's own Insert > Zoom > Section Zoom dialog, so the"
                    + " tiles can go in without leaving the pane.",
                    "Tick the sections you want and click Insert. They arrive in a pile;"
                    + " the next button sorts that out.",
                    "This is a shortcut to PowerPoint's command, not something PowerPanes"
                    + " does itself -- there is no API that creates a Zoom, which is why"
                    + " this step exists at all.",
                    "It is gray until the deck has sections to zoom to."),
                Icon.GridCenter, "Arrange the tiles", Tips.Write("Arrange the tiles",
                    "Sizes every Zoom tile on this slide to the shape of a slide and lays"
                    + " them out in a grid, centered.",
                    "It also clears the Zoom border on every tile.",
                    "PowerPoint will not let an add-in CREATE a Zoom, so insert them first"
                    + " with the button beside this one. Then press this.",
                    "To change the arrangement afterwards, select them and use PowerGrid."));
            _actions.Picked += delegate (TileStrip strip, int index)
            {
                // Pressing the tile we were pointing at is the nudge being taken.
                if (_actions.Nudge == index) _actions.Nudge = -1;
                Run(index);
            };
            AddRow(null, _actions, Theme.S(TileStrip.Height2Line));

            // A TOGGLE, NOT A CHOICE, so it is a MultiToggle strip of one -- the same
            // control the Transition section uses for "advance on click".
            _progress = new IconStrip(Theme) { MultiToggle = true };
            _progress.SetItems(Tip,
                Icon.Visited, Tips.Write("Auto dim presented sections",
                    "While a show is running, a Roadmap tile goes dark once you have been"
                    + " into that section -- so you can see at a glance what is left.",
                    "It is drawn OVER the show and your deck is never changed. It clears"
                    + " itself when the show ends, and a new show starts clean.",
                    "It knows which tile you went into by watching where you clicked, so"
                    + " it does not care what order the sections are in or whether you"
                    + " skipped some. Go back into a section and the tile stays dark.",
                    "It only works where PowerPanes is installed. A deck handed to somebody"
                    + " else looks exactly as it always did."));
            _progress.SetOn(0, Roadmap.Progress.Enabled);
            _progress.Picked += delegate (IconStrip strip, int index)
            {
                Settings.Write(Settings.ShowProgress, strip.IsOn(0));
                Log.Write("PowerPath progress mark: " + (strip.IsOn(0) ? "on" : "off"));
            };

            // A SECOND WAY OUT, FOR WHEN THE FIRST ONE DID NOT RUN. The marks are removed
            // at both ends of a show already, so pressing this usually finds nothing -- and
            // that is the point of having it. SlideShowEnd is an event, and PowerPoint
            // closing mid-show, a crash, or reloading the add-in while a show is running
            // each skip it. The owner asked for exactly this fallback.
            _clear = new IconStrip(Theme) { ShowsSelection = false };
            _clear.SetItems(Tip,
                Icon.Trash, Tips.Write("Clear the dim marks",
                    "Deletes every dim overlay PowerPanes has left on this deck.",
                    "Normally there is nothing to delete: the marks go in when a show"
                    + " starts and come out when it ends, so they never reach a saved"
                    + " file. This is here for the times the end of a show was never"
                    + " announced -- PowerPoint closing mid-presentation, or the add-in"
                    + " being reloaded while one was running.",
                    "It only ever touches shapes PowerPanes named itself, and it leaves a"
                    + " saved deck saved."));
            _clear.Picked += delegate { ClearMarks(); };

            var dim = new RowStack(Theme);
            dim.Add(_progress, Theme.S(24));
            // A GAP WIDE ENOUGH TO READ AS A GAP. Side by side these are two icon strips
            // of one button each, and without it they look like a single two-button strip
            // -- which would say the toggle and the action are the same kind of thing.
            dim.Add(Spacer(), Theme.S(10));
            dim.Add(_clear, Theme.S(24));
            dim.AddSpacer();
            AddRow("Auto dim", dim);
        }

        /// <summary>A roadmap belongs to the deck, so this needs a slide and nothing selected.</summary>
        public override bool AppliesTo(ShapeContext context)
        {
            return context.Slide != null;
        }

        public override void Read(ShapeContext context)
        {
            _context = context;
            bool on = context.Slide != null && context.Application != null;
            _actions.SetItemEnabled(BuildItem, on);
            _actions.SetItemEnabled(TilesItem, on);
            // PowerPoint is the authority on whether Section Zoom applies -- it reports
            // disabled when the deck has no sections, which is exactly the case where
            // pressing it would be pointless.
            _actions.SetItemEnabled(ZoomItem, on && Mso.Enabled(context.Application, Mso.SectionZoom));
            // The ribbon is not the only way this can change, so it is read back rather
            // than remembered -- a second pane, or a new window, must not show a stale tick.
            _progress.SetOn(0, Roadmap.Progress.Enabled);
        }

        private void Run(int index)
        {
            if (index == BuildItem) Build();
            else if (index == ZoomItem)
            {
                Mso.Execute(_context.Application, Mso.SectionZoom);
                // The dialog is PowerPoint's and we are not told when it closes, so the
                // next step is pointed at straight away. It costs nothing if he cancels.
                Nudge(TilesItem, "Now press Arrange the tiles to size them and lay them out.");
            }
            else if (index == TilesItem) Report("Arrange the tiles", TileCommand.Run);
        }

        private void Build()
        {
            if (_context.Application == null) return;

            RoadmapRequest request = null;
            try
            {
                using (var dialog = new RoadmapDialog(Theme))
                {
                    if (dialog.ShowDialog(Owner()) != DialogResult.OK) return;
                    if (dialog.Sections.Count == 0) return;
                    request = new RoadmapRequest
                    {
                        Sections = dialog.Sections,
                        Images = dialog.Images
                    };
                }
            }
            catch (Exception ex)
            {
                Log.Error("opening the PowerPath dialog", ex);
                return;
            }

            RoadmapRequest captured = request;
            // ONLY POINT AT THE NEXT STEP IF THERE WAS ONE. A build that refused -- no
            // sections, no slides, a deck that would not take them -- has already said so
            // in a warning box, and lighting up the button behind it would be the add-in
            // cheerfully carrying on from a thing that did not happen.
            if (Report("Build a roadmap",
                       delegate (dynamic app) { return RoadmapCommand.Run(app, captured); }))
                Nudge(ZoomItem, "Next: press Insert Zooms, tick the sections, then click Insert.");
        }

        /// <summary>Lights a tile and says what to do next. See <see cref="LoudTip.PointAt"/>.</summary>
        private void Nudge(int index, string what) { _loud.PointAt(_actions, index, what); }

        /// <summary>
        /// Deletes the dim overlays from the deck in front, and says what it found.
        ///
        /// IT STILL REPORTS EVEN WHEN THERE WAS NOTHING, because a button that does nothing
        /// visible and says nothing is indistinguishable from a button that is broken --
        /// and the expected answer here IS zero. What went is the MESSAGE BOX (owner,
        /// 2026-12-04: "No need for this dialog after the Clear the Dim Marks command").
        /// A modal dialog for a result nobody is waiting for costs a click to dismiss and
        /// takes the focus to do it; the orange tip says the same sentence beside the
        /// button that was pressed and goes away by itself. Third command to lose a dialog
        /// this way -- see LoudTip.
        /// </summary>
        private void ClearMarks()
        {
            if (_context.Application == null) return;
            dynamic presentation = null;
            try { presentation = _context.Application.ActivePresentation; }
            catch (Exception ex) { Log.Write("no presentation to clear marks from: " + ex.Message); }

            int removed = Roadmap.Progress.Sweep(presentation);
            string said = removed < 0
                ? "PowerPanes could not read this deck, so nothing was changed."
                : removed == 0
                    ? "No dim marks to clear -- which is the normal answer. They come out"
                      + " by themselves when a show ends."
                    : "Cleared " + removed + (removed == 1 ? " dim mark." : " dim marks.");

            _clear.Flash(0);
            try { _loud.Say(said, _clear, 0, _clear.Height + 2, 4000); }
            catch (Exception ex) { Log.Error("reporting the dim-mark sweep", ex); }
            Log.Write("clear the dim marks: " + said);
        }

        /// <summary>An empty control, used to open a gap inside a RowStack.</summary>
        private Control Spacer()
        {
            return new Label { Text = string.Empty, BackColor = Theme.Background };
        }

        private IWin32Window Owner()
        {
            return Host.Owner(_context.Application);
        }

        /// <summary>
        /// Runs a command and says what it did. The same shape as PauseSection's, and for
        /// the same reason: nothing may escape into PowerPoint from a button handler, and
        /// a command that rewrites slides has to report what it rewrote.
        /// </summary>
        /// <summary>True when the command ran to the end.</summary>
        private bool Report(string title, Func<dynamic, string> command)
        {
            if (_context.Application == null) return false;
            try
            {
                Log.Write(title + " (PowerPath): starting");
                string report = command(_context.Application);
                Log.Write(title + " (PowerPath): done");
                // A COMMAND MAY HAVE NOTHING TO SAY. Returning null means the result speaks
                // for itself on the slide, and a dialog would only be in the way.
                if (!string.IsNullOrEmpty(report))
                    MessageBox.Show(Owner(), report, "PowerPanes - " + title,
                                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return true;
            }
            catch (CommandException ex)
            {
                Log.Write(title + ": stopped - " + ex.Message);
                MessageBox.Show(Owner(), ex.Message, "PowerPanes - " + title,
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            catch (Exception ex)
            {
                Log.Error(title, ex);
                MessageBox.Show(Owner(),
                    "Something went wrong and the deck may be half built -- press Ctrl+Z"
                    + " to put it back.\n\n" + ex.Message
                    + "\n\nThe details are in:\n" + Log.Path_,
                    "PowerPanes - " + title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }
    }
}
