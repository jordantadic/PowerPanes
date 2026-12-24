using System;
using System.Windows.Forms;
using PowerPanes.AddIn.VideoSegments;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// PowerPause: taking ONE embedded video and splitting it across several slides, so it
    /// stops at the points that matter and a click carries on from where it left off.
    ///
    /// THE FOUR BUTTONS ARE THE WORKFLOW IN ORDER, read left to right and top to bottom.
    /// Mark the pause points, take one back if it was wrong, split, and merge back if the
    /// split itself was wrong.
    ///
    /// WHY TWO OF THEM GO THROUGH THE RIBBON AND NOT THE OBJECT MODEL: a bookmark lands
    /// where the PLAYHEAD is, and the playhead is not in the object model. See
    /// <see cref="Mso"/>. The same button then grays itself out by asking PowerPoint
    /// whether its own command is available, which cannot drift from what the ribbon does.
    ///
    /// SPOTLIGHT IS A THIRD PAIR AND IT IS DELIBERATELY THE LAST ROW. It is not part of
    /// the splitting workflow above -- it is what you do to a slide AFTER the chapters
    /// exist, and it depends on them: the frame it aims at is the next chapter's opening
    /// frame. See <see cref="VideoSegments.SpotlightCommand"/>, which has the whole
    /// derivation. Two buttons rather than one, at the owner's request and for the right
    /// reason: the shape is a judgement about what matters in a frame, and nothing here
    /// can make it for him.
    ///
    /// POSTER FRAME AND START WERE REMOVED HERE ON 2026-11-30 at the owner's request, and
    /// neither was lost. Poster Frame is one press of a ribbon command and belongs on the
    /// Playback tab with the rest of the video's appearance; Start is now written by
    /// <see cref="VideoSegments.VideoDefaults"/> the moment a video is inserted, which is
    /// where the owner wanted the decision made rather than visited afterwards. What is
    /// left is the four commands that exist nowhere else.
    /// </summary>
    internal class PauseSection : LabeledSection
    {
        private const int AddBookmarkItem = 0;
        private const int RemoveBookmarkItem = 1;

        private const int SplitItem = 0;
        private const int MergeItem = 1;

        private const int PositionItem = 0;
        private const int ProduceItem = 1;

        private readonly TileStrip _bookmarks;
        private readonly TileStrip _slides;
        private readonly TileStrip _spotlight;
        private readonly LoudTip _loud;

        private ShapeContext _context = ShapeContext.Empty();

        internal PauseSection(PaneTheme theme) : base(theme)
        {
            _loud = new LoudTip(theme);
            _bookmarks = new TileStrip(theme);
            _bookmarks.SetItems(Tip,
                Icon.BookmarkAdd, "Add Bookmark", Tips.Write("Add Bookmark",
                    "Drops a pause point at the frame the video is showing right now.",
                    "Play the video in the editing view, pause where you want the break,"
                    + " then press this. It is PowerPoint's own command, so it lands exactly"
                    + " where its playhead is."),
                Icon.BookmarkRemove, "Remove Bookmark", Tips.Write("Remove Bookmark",
                    "Takes out the bookmark that is currently selected on the video's"
                    + " timeline."));
            _bookmarks.Picked += delegate (TileStrip strip, int index) { Bookmark(index); };
            AddRow(null, _bookmarks, theme.S(TileStrip.Height2Line));

            _slides = new TileStrip(theme);
            _slides.SetItems(Tip,
                Icon.SplitScenes, "Split at Bookmarks", Tips.Write("Split at Bookmarks",
                    "Turns this one slide into one slide per CHAPTER, cut at the bookmarks.",
                    "Each new slide plays its own piece and then stops, so a click moves"
                    + " you on. The bookmarks are removed afterwards, because the slides"
                    + " have replaced them."),
                Icon.MergeScenes, "Merge Videos/Slides", Tips.Write("Merge Videos/Slides",
                    "Joins neighboring slides of the same video back into one.",
                    "Select the slide before a pause and the slide after it. Their notes"
                    + " are joined in order.",
                    "It was Merge Segments, then Merge Scenes, and the owner renamed it"
                    + " again on 2026-11-30 -- what is being joined is both the video and"
                    + " the slides carrying it. The pieces themselves are CHAPTERS, which"
                    + " he settled on 2026-12-01."));
            _slides.Picked += delegate (TileStrip strip, int index) { Slides(index); };
            AddRow(null, _slides, theme.S(TileStrip.Height2Line));

            _spotlight = new TileStrip(theme);
            _spotlight.SetItems(Tip,
                Icon.SpotlightAim, "Position Spotlight", Tips.Write("Position Spotlight",
                    "Shows you the frame this slide will be sitting on when its video"
                    + " stops, and gives you an orange shape to drag over the part you want"
                    + " the spotlight to show.",
                    "THE FRAME COMES FROM THE NEXT SLIDE, which sounds wrong and is not."
                    + " Each slide plays its own chapter and freezes on that chapter's last"
                    + " frame -- which is the next chapter's FIRST frame, and that is the"
                    + " picture PowerPoint holds for the next slide. So you aim at the real"
                    + " thing instead of guessing.",
                    "IT LOOKS FOR THE MOUSE POINTER in that frame and starts the shape on"
                    + " it. The shape is 2.5 inches square, so one drag of the yellow handle"
                    + " makes it a circle. If no pointer is found it starts in the middle"
                    + " and the tip under Produce Spotlight says so.",
                    "Size the shape and round its corners with the yellow handle. Any other"
                    + " shape works just as well: replace it and leave only yours selected.",
                    "The frame is a temporary picture laid over the slide. Produce"
                    + " Spotlight takes it away again.",
                    "On the last slide there is no following chapter, so it shows this"
                    + " slide's own first frame and says so."),
                Icon.SpotlightMake, "Produce Spotlight", Tips.Write("Produce Spotlight",
                    "Cuts your shape out of a full-slide rectangle and makes the result the"
                    + " spotlight: black at 50%, no outline, front of the z-order, and a"
                    + " Fade entrance After Previous over 0.5 s so it arrives when the"
                    + " video stops.",
                    "It also takes the temporary frame away.",
                    "Those five settings are the whole reason this is a button. Each one is"
                    + " easy by hand and getting any one of them wrong -- a hairline"
                    + " outline, a spotlight behind the gradient, a Fade On Click -- does"
                    + " not show up until the deck is on a projector.",
                    "It will not make a second one on a slide that already has a Spotlight:"
                    + " two sheets of 50% black read as 75% and look like a fault."));
            _spotlight.Picked += delegate (TileStrip strip, int index)
            {
                // Pressing the tile we were pointing at is the nudge being taken.
                if (_spotlight.Nudge == index) _spotlight.Nudge = -1;
                Spotlight(index);
            };
            AddRow(null, _spotlight, theme.S(TileStrip.Height2Line));
        }

        public override bool AppliesTo(ShapeContext context)
        {
            // The slide is the unit of work here, not the selection: Split acts on a slide
            // and Merge acts on several, neither of which needs a shape selected.
            return context.Slide != null && context.Video != null;
        }

        public override void Read(ShapeContext context)
        {
            _context = context;
            if (!AppliesTo(context)) return;

            dynamic app = context.Application;
            _bookmarks.SetItemEnabled(AddBookmarkItem, Mso.Enabled(app, Mso.AddBookmark));
            _bookmarks.SetItemEnabled(RemoveBookmarkItem, Mso.Enabled(app, Mso.RemoveBookmark));
            _slides.SetItemEnabled(SplitItem, true);
            // Merge needs two slides to join. Saying so by graying out beats a dialog that
            // explains it after the press.
            _slides.SetItemEnabled(MergeItem, context.SelectedSlides >= 2);

            // Both always offered. Position reports what frame it found rather than
            // graying out, because the one case worth warning about -- the last slide of a
            // deck -- still does something useful, and Produce's refusals are sentences
            // that say what to do next. A grayed button says neither.
            _spotlight.SetItemEnabled(PositionItem, true);
            _spotlight.SetItemEnabled(ProduceItem, true);
        }

        /// <summary>
        /// PowerPoint's window, so these reports cannot open on a screen that is switched
        /// off. See <see cref="Host"/> -- this path used to show them with no owner at all.
        /// </summary>
        private System.Windows.Forms.IWin32Window Owner()
        {
            return Host.Owner(_context.Application);
        }

        private void Press(string id)
        {
            if (_context.Application == null) return;
            Mso.Execute(_context.Application, id);
        }

        private void Bookmark(int index)
        {
            if (index == AddBookmarkItem) Press(Mso.AddBookmark);
            else if (index == RemoveBookmarkItem) Press(Mso.RemoveBookmark);
        }

        private void Slides(int index)
        {
            if (index == SplitItem) RunCommand("Split at Bookmarks", SplitCommand.Run);
            else if (index == MergeItem) RunCommand("Merge Videos/Slides", MergeCommand.Run);
        }

        /// <summary>
        /// The two Spotlight presses, which report NOTHING when they work.
        ///
        /// ## NO BOX AFTER EITHER ONE, AT THE OWNER'S REQUEST
        ///
        /// "Can you also remove the two pop-up prompts after each tool ... I feel like the
        /// tooltips are good enough." He is right, and the reason is worth keeping: both
        /// presses CHANGE THE SLIDE IN FRONT OF HIM. A frame appears with a shape on it; a
        /// spotlight appears and is left selected. A dialog describing what he is already
        /// looking at is a keystroke charged for nothing -- unlike Split and Merge above,
        /// which rewrite several slides at once and really do need to account for it.
        ///
        /// ## A REFUSAL STILL OPENS A BOX, AND THAT IS NOT AN OVERSIGHT
        ///
        /// What goes is the SUCCESS report. A refusal -- this slide already has a
        /// Spotlight, there is no shape to cut one out of -- is the opposite case: nothing
        /// changed on screen, so with no box the button would look broken. Those messages
        /// are sentences saying what to do next, and they have to be read.
        ///
        /// ## AND THE SECOND PRESS IS POINTED AT
        ///
        /// "I still think it's worth highlighting the 'Produce Spotlight' command in orange
        /// too and showing an orange tooltip that suggests clicking the tool after
        /// positioning the orange shape." Same mechanism PowerPath uses between its three
        /// steps -- see <see cref="LoudTip.PointAt"/>. The wording follows what actually
        /// happened: a shape that landed on a mouse pointer asks to be CHECKED, a shape
        /// sitting in the middle of the slide asks to be MOVED, and those are different
        /// instructions.
        /// </summary>
        private void Spotlight(int index)
        {
            if (index == PositionItem)
            {
                SpotlightAim aim;
                if (!RunQuietly("Position Spotlight", SpotlightCommand.PositionAimed, out aim)) return;
                _loud.PointAt(_spotlight, ProduceItem,
                    aim.Reused
                        ? "Frame refreshed, your shape left where it was. Press Produce Spotlight when the aim is right."
                        : aim.OnPointer
                          ? "The mouse pointer was found, so the shape is on it. Check the aim, then press Produce Spotlight."
                          : "Position the orange shape over the area of focus, then press Produce Spotlight.");
            }
            else if (index == ProduceItem)
            {
                string report;
                RunQuietly("Produce Spotlight", SpotlightCommand.Produce, out report);
            }
        }

        /// <summary>
        /// Split and Merge rewrite slides, so they report what they did -- the same
        /// commands and the same reports the PowerPanes tab used to give, now reached only
        /// from here. Nothing may escape into PowerPoint from a button handler.
        ///
        /// SPOTLIGHT DELIBERATELY DOES NOT COME THROUGH HERE ANY MORE. See
        /// <see cref="Spotlight"/> for why those two are silent when they succeed.
        /// </summary>
        private void RunCommand(string title, Func<dynamic, string> command)
        {
            string report;
            if (RunQuietly(title, command, out report))
                MessageBox.Show(Owner(), report, "PowerPanes - " + title,
                                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        /// <summary>
        /// Runs a command, says nothing when it works, and opens a box when it does not.
        ///
        /// IT RETURNS WHAT THE COMMAND RETURNED, which is why it is generic rather than
        /// just a bool. Spotlight's Position hands back a small object saying whether the
        /// shape landed on a mouse pointer, and the pane words its next-step tip from it --
        /// a fact that used to reach him in the prose of a message box that no longer
        /// exists.
        /// </summary>
        private bool RunQuietly<T>(string title, Func<dynamic, T> command, out T result)
        {
            result = default(T);
            if (_context.Application == null) return false;
            try
            {
                Log.Write(title + " (from PowerPause): starting");
                result = command(_context.Application);
                Log.Write(title + " (from PowerPause): done");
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
                    "Something went wrong and the slide may be half changed -- press Ctrl+Z"
                    + " to put it back.\n\n" + ex.Message
                    + "\n\nThe details are in:\n" + Log.Path_,
                    "PowerPanes - " + title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }
    }
}
