using System;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Running one of PowerPoint's OWN commands, by its ribbon id.
    ///
    /// Used where PowerPoint knows something the object model will not tell us. Adding a
    /// bookmark is the clearest case: a bookmark goes where the PLAYHEAD is, and nothing in
    /// the object model reports the playhead. `MediaBookmarks.Add` would take a position in
    /// milliseconds that this add-in has no way to know, so it would have to invent one --
    /// and a pause point in the wrong place is worse than no button.
    ///
    /// EVERY ID HERE WAS CHECKED WITH GetEnabledMso AGAINST THIS BUILD, which answers
    /// cleanly for a real id and raises "Value does not fall within the expected range" for
    /// an invented one. Of ten candidates tried for the video Start setting, nine were
    /// invented; that ratio is why nothing here is written from memory.
    /// </summary>
    internal static class Mso
    {
        internal const string AddBookmark = "VideoBookmarkAdd";
        internal const string RemoveBookmark = "VideoBookmarkRemove";
        internal const string PosterFrame = "VideoPosterFrameCurrent";
        /// <summary>Ctrl+G and Ctrl+Shift+G. Probed 2026-12-24: labels "Group" and "Ungroup".</summary>
        internal const string ObjectsGroup = "ObjectsGroup";
        internal const string ObjectsUngroup = "ObjectsUngroup";
        /// <summary>
        /// The Options window, which opens on its General page. Probed 2026-12-24 as the only
        /// way in to the Office theme; see <see cref="OfficeTheme"/>.
        /// </summary>
        internal const string Options = "ApplicationOptionsDialog";
        internal const string AnimationPane = "AnimationCustom";

        /// <summary>
        /// PowerPoint's own Crop, pressed on the selection: the handles appear and the
        /// next drag crops. There is no object-model equivalent of the HANDLES, only of
        /// the resulting crop amounts, so the button has to be the ribbon's.
        ///
        /// PROBED AGAINST THIS BUILD 2026-12-04, with a picture selected, and the near
        /// misses are worth recording because almost everything plausible is wrong:
        /// `PictureCrop` EXISTS (label "Crop") and `PictureCropAspectRatioMenu` EXISTS
        /// (label "Aspect Ratio"), while `Crop`, `CropMenu`, `PictureCropMenu`,
        /// `PictureCropToFill`, `PictureCropToFit`, `CropFill`, `CropFit`,
        /// `PictureCropAspectRatioGallery`, `CropToAspectRatio`, `PictureFillFrame`,
        /// `PictureFitFrame` and `PictureCropToShape` are not idMso values at all.
        ///
        /// So Crop to Fill and Crop to Fit have NO id to press. They are done in the
        /// object model or not at all -- see SizePositionSection for why they are not.
        /// </summary>
        internal const string PictureCrop = "PictureCrop";

        /// <summary>Undoes every crop and format and puts the picture back at its own size.</summary>
        internal const string PictureResetAndSize = "PictureResetAndSize";

        /// <summary>Undoes the formatting but keeps the size. Probed 2026-12-04.</summary>
        internal const string PictureReset = "PictureReset";

        /// <summary>
        /// The Size and Position pane, PowerPoint's own. Probed 2026-12-04: enabled with
        /// an ordinary shape selected, so it is the honest "everything else" for anything
        /// this section deliberately leaves out.
        /// </summary>
        internal const string SizeAndPosition = "ObjectSizeAndPositionDialog";

        /// <summary>
        /// PowerPoint's Effect Options dialog -- sound, after-animation dimming, animate
        /// text by word or letter, repeat, rewind.
        ///
        /// IT IS NOT CALLED WHAT IT LOOKS LIKE. Measured 2026-12-03: `GetLabelMso` answers
        /// "More Options..." for this id, and all 28 spellings anybody would try first --
        /// `AnimationEffectOptions`, `AnimationEffectOptionsDialog`,
        /// `CustomAnimationEffectOptions`, `EffectOptions` and the rest -- are not idMso
        /// values at all. A sweep of all 7,000 legacy control ids across 169 command bars
        /// found no "Effect Options" caption either, so this id is the only route.
        ///
        /// **It reports DISABLED until the Animations tab is in front**, as do
        /// `AnimationDuration` and `AnimationDelay` beside it, even with an animated shape
        /// selected. See PlayPane.EffectOptions for what has to happen first.
        /// </summary>
        internal const string EffectOptions = "EffectOptionsDialog";

        /// <summary>
        /// Insert &gt; Zoom &gt; Section Zoom, which raises PowerPoint's own dialog. This
        /// is the one step of PowerPath that an add-in cannot do for itself -- there is no
        /// API that creates a Zoom -- so the button beside it just presses this.
        ///
        /// CHECKED AGAINST THIS BUILD 2026-12-01, and the neighbours are worth recording
        /// because four of six guesses were wrong: `SectionZoomInsert` and
        /// `SlideZoomInsert` exist; `ZoomInsert`, `SummaryZoomInsert`, `InsertSectionZoom`
        /// and `InsertSlideZoom` are not idMso values at all.
        ///
        /// **It reports disabled when the deck has no sections**, which is correct and is
        /// why the button is grayed rather than raising a dialog that explains itself.
        /// </summary>
        /// <summary>
        /// Merge Shapes &gt; Subtract, pressed on the current selection.
        ///
        /// THE RIBBON AND NOT ShapeRange.MergeShapes, which cannot be reached late-bound
        /// from here at all: through dynamic it fails with "Could not convert argument 0",
        /// and through InvokeMember with a boxed int it fails with DISP_E_TYPEMISMATCH.
        /// Measured 2026-11-27 and recorded in ShapesSection, which does its five merges
        /// the same way; Spotlight now does its one.
        /// </summary>
        internal const string ShapesSubtract = "ShapesSubtract";

        internal const string SectionZoom = "SectionZoomInsert";

        /// <summary>
        /// Animations > Preview, and the ONLY play command an add-in can reach. MEASURED
        /// 2026-12-01: AnimationPlayAll, AnimationPlayFrom and AnimationPlaySelected -- the
        /// three buttons at the top of PowerPoint's own Animation Pane -- are not idMso
        /// values at all, and GetEnabledMso rejects each of them outright. So "play from
        /// here" cannot be offered, however much it is wanted.
        /// </summary>
        internal const string AnimationPreview = "AnimationPreview";

        /// <summary>
        /// Whether PowerPoint would let the user press this right now.
        ///
        /// This is how the video buttons decide to gray out, and it is better than any test
        /// this add-in could write: PowerPoint is the authority on whether Add Bookmark
        /// applies, and asking it cannot drift from what the ribbon does.
        /// </summary>
        internal static bool Enabled(dynamic application, string id)
        {
            try { return (bool)application.CommandBars.GetEnabledMso(id); }
            catch { return false; }
        }

        /// <summary>Presses it. Returns false if PowerPoint refused, which is not an error.</summary>
        internal static bool Execute(dynamic application, string id)
        {
            try
            {
                application.CommandBars.ExecuteMso(id);
                return true;
            }
            catch (Exception ex)
            {
                Log.Write("ExecuteMso(" + id + ") failed: " + ex.Message);
                return false;
            }
        }
    }
}
