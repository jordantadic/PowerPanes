using System;
using System.Collections.Generic;

namespace PowerPanes.AddIn.VideoSegments
{
    /// <summary>
    /// Every PowerPoint call the video commands make, in one place, late-bound.
    /// The constants and the ordering here were measured against PowerPoint 16.0.17932
    /// on 2026-11-24 -- see docs/powerpoint-findings.md before changing any of them.
    /// </summary>
    internal static class Ppt
    {
        // --- object model constants (names from the Office enumerations) ---
        internal const int PpMediaTypeMovie = 3;          // PpMediaType
        internal const int MsoShapeRectangle = 1;         // MsoAutoShapeType
        internal const int MsoTrue = -1;
        internal const int MsoFalse = 0;

        internal const int MsoAnimEffectFly = 2;          // writes presetID 2 / presetClass entr / presetSubtype 4
        internal const int MsoAnimEffectMediaPlay = 83;   // the video Play effect
        internal const int MsoAnimateLevelNone = 0;
        internal const int MsoAnimTriggerWithPrevious = 2;
        internal const int MsoAnimTriggerAfterPrevious = 3;

        internal const int MsoGradientHorizontal = 1;     // bands run across, so color runs top to bottom (ang 5400000)
        internal const int PpPlaceholderBody = 2;         // PpPlaceholderType

        // PpSelectionType. Measured 2026-11-24: slides are 1, NOT 2. Getting this wrong is
        // quiet -- with shapes selected, Selection.SlideRange still returns the slide, so a
        // single-slide command appears to work while a multi-slide one silently sees nothing.
        internal const int PpSelectionNone = 0;
        internal const int PpSelectionSlides = 1;
        internal const int PpSelectionShapes = 2;
        internal const int PpSelectionText = 3;

        /// <summary>Fade, as written by the approved deck. Measured, not from documentation.</summary>
        internal const int PpEffectFadeSmoothly = 3849;
        internal const int PpEffectNone = 0;
        internal const double FadeSeconds = 0.7;

        internal const double GradientFlyInSeconds = 0.5;
        internal const double GradientBarHeightPoints = 36.0;   // 0.5 in
        internal const string GradientBarName = "Gradient (bottom)";

        // --- slide and shape lookup ---

        /// <summary>The slide being worked on, in Normal view or the slide sorter.</summary>
        internal static dynamic ActiveSlide(dynamic app)
        {
            dynamic window;
            try { window = app.ActiveWindow; }
            catch { throw new CommandException("Open a presentation first."); }

            // Whatever is selected -- slides, a shape, some text -- the selection knows which
            // slide it is on. Only an empty selection has nothing to offer.
            try
            {
                dynamic selection = window.Selection;
                if ((int)selection.Type != PpSelectionNone) return selection.SlideRange[1];
            }
            catch { /* fall through to the view */ }

            try { return window.View.Slide; }
            catch { throw new CommandException("Select the slide with the video on it first."); }
        }

        /// <summary>
        /// The slides the presenter has selected, in slide order. PowerPoint hands back a
        /// selection in click order, which is not necessarily the order they sit in the deck.
        /// </summary>
        internal static List<dynamic> SelectedSlides(dynamic app)
        {
            dynamic window;
            try { window = app.ActiveWindow; }
            catch { throw new CommandException("Open a presentation first."); }

            var slides = new List<dynamic>();
            try
            {
                dynamic selection = window.Selection;
                if ((int)selection.Type != PpSelectionSlides) return slides;
                dynamic range = selection.SlideRange;
                int count = (int)range.Count;
                for (int i = 1; i <= count; i++) slides.Add(range[i]);
            }
            catch
            {
                return slides;
            }

            slides.Sort((a, b) => ((int)a.SlideIndex).CompareTo((int)b.SlideIndex));
            return slides;
        }

        internal static List<dynamic> Shapes(dynamic slide)
        {
            var list = new List<dynamic>();
            dynamic shapes = slide.Shapes;
            int count = (int)shapes.Count;
            for (int i = 1; i <= count; i++) list.Add(shapes[i]);
            return list;
        }

        /// <summary>
        /// Enough of a video's properties to tell whether two slides hold the same one.
        /// The object model exposes no identity for an embedded media part, so this compares
        /// what it does expose. Merge pairs it with a check that the segments touch, which
        /// together make a different video of identical length and encoding implausible.
        /// </summary>
        internal static string MediaFingerprint(dynamic mediaFormat)
        {
            var parts = new List<string>();
            Action<string, Func<object>> add = (label, read) =>
            {
                try { parts.Add(label + "=" + Convert.ToString(read())); }
                catch { parts.Add(label + "=?"); }
            };

            add("len", () => mediaFormat.Length);
            add("w", () => mediaFormat.SampleWidth);
            add("h", () => mediaFormat.SampleHeight);
            add("fps", () => mediaFormat.VideoFrameRate);
            add("vc", () => mediaFormat.VideoCompressionType);
            add("ac", () => mediaFormat.AudioCompressionType);
            add("asr", () => mediaFormat.AudioSamplingRate);
            return string.Join("|", parts.ToArray());
        }

        internal static int MediaTypeOf(dynamic shape)
        {
            try { return (int)shape.MediaType; }
            catch { return -1; }
        }

        /// <summary>The one video on the slide. Refuses to guess when there are none or several.</summary>
        internal static dynamic FindSingleVideo(dynamic slide)
        {
            var videos = new List<dynamic>();
            foreach (var shape in Shapes(slide))
                if (MediaTypeOf(shape) == PpMediaTypeMovie) videos.Add(shape);

            if (videos.Count == 0)
                throw new CommandException("This slide has no video on it.");
            if (videos.Count > 1)
                throw new CommandException(
                    "This slide has " + videos.Count + " videos on it. Split works on a slide with one video, "
                    + "so that it is clear which one the chapters come from.");
            return videos[0];
        }

        internal static dynamic FindShapeByName(dynamic slide, string name)
        {
            foreach (var shape in Shapes(slide))
            {
                string shapeName;
                try { shapeName = (string)shape.Name; }
                catch { continue; }
                if (string.Equals(shapeName, name, StringComparison.OrdinalIgnoreCase)) return shape;
            }
            return null;
        }

        // --- bookmarks ---

        internal static List<double> BookmarkPositions(dynamic mediaFormat)
        {
            var positions = new List<double>();
            dynamic bookmarks = mediaFormat.MediaBookmarks;
            int count = (int)bookmarks.Count;
            for (int i = 1; i <= count; i++) positions.Add(Convert.ToDouble(bookmarks[i].Position));
            return positions;
        }

        /// <summary>Segments replace bookmarks, so a segment slide carries none.</summary>
        internal static void ClearBookmarks(dynamic mediaFormat)
        {
            dynamic bookmarks = mediaFormat.MediaBookmarks;
            for (int i = (int)bookmarks.Count; i >= 1; i--) bookmarks[i].Delete();
        }

        // --- trim and poster ---

        /// <summary>
        /// Poster frame first, then the trim, and never the other way round.
        /// SetDisplayPicture seeks from absolute zero but validates its argument against the
        /// TRIMMED length, so on a short segment late in a video the frame it needs is out of
        /// range: the call is rejected and the old poster silently stays. Measured 2026-11-24.
        /// </summary>
        internal static void SetSegment(dynamic mediaFormat, int fullDurationMs, Segment segment, bool setPoster)
        {
            // Clear any existing trim so the poster argument is judged against the full length.
            mediaFormat.StartPoint = 0;
            mediaFormat.EndPoint = fullDurationMs;

            if (setPoster) mediaFormat.SetDisplayPicture(segment.StartMs);

            mediaFormat.StartPoint = segment.StartMs;
            mediaFormat.EndPoint = segment.EndMs;
        }

        // --- the gradient bar ---

        /// <summary>
        /// The bar that flies in when a segment finishes: full slide width, 0.5 in tall, on the
        /// bottom edge, black, fully transparent at the top down to 50% at the bottom, no outline.
        /// Reused if the slide already has one, as the workflow requires.
        /// </summary>
        internal static dynamic EnsureGradientBar(dynamic slide, dynamic presentation)
        {
            dynamic existing = FindShapeByName(slide, GradientBarName);
            if (existing != null) return existing;

            double slideWidth = Convert.ToDouble(presentation.PageSetup.SlideWidth);
            double slideHeight = Convert.ToDouble(presentation.PageSetup.SlideHeight);

            dynamic bar = slide.Shapes.AddShape(
                MsoShapeRectangle, 0, slideHeight - GradientBarHeightPoints, slideWidth, GradientBarHeightPoints);
            bar.Name = GradientBarName;

            dynamic fill = bar.Fill;
            fill.Visible = MsoTrue;
            fill.ForeColor.RGB = 0;                           // black
            fill.TwoColorGradient(MsoGradientHorizontal, 1);  // top to bottom

            dynamic stops = fill.GradientStops;
            stops[1].Position = 0;
            stops[1].Color.RGB = 0;
            stops[1].Transparency = 1.0;                      // invisible at the top
            stops[2].Position = 1;
            stops[2].Color.RGB = 0;
            stops[2].Transparency = 0.5;                      // half strength at the bottom

            // Without this the rectangle keeps the theme outline from its p:style lnRef.
            bar.Line.Visible = MsoFalse;

            return bar;
        }

        // --- animation ---

        internal static List<dynamic> Effects(dynamic slide)
        {
            var list = new List<dynamic>();
            dynamic sequence = slide.TimeLine.MainSequence;
            int count = (int)sequence.Count;
            for (int i = 1; i <= count; i++) list.Add(sequence[i]);
            return list;
        }

        internal static int ShapeIdOf(dynamic effect)
        {
            try { return (int)effect.Shape.Id; }
            catch { return -1; }
        }

        /// <summary>
        /// The video plays automatically for the segment's length, then the bar flies in.
        /// Setting the play effect's duration is enough: the bar is triggered "after previous",
        /// so PowerPoint writes both the play duration and the bar's delay from this one value.
        /// </summary>
        internal static void ApplySegmentTiming(dynamic slide, dynamic video, dynamic gradientBar, int lengthMs)
        {
            dynamic sequence = slide.TimeLine.MainSequence;
            int videoId = (int)video.Id;
            int barId = (int)gradientBar.Id;

            dynamic playEffect = null;
            dynamic barEffect = null;
            foreach (var effect in Effects(slide))
            {
                int id = ShapeIdOf(effect);
                if (id == videoId && playEffect == null) playEffect = effect;
                else if (id == barId && barEffect == null) barEffect = effect;
            }

            if (playEffect == null)
            {
                playEffect = sequence.AddEffect(
                    video, MsoAnimEffectMediaPlay, MsoAnimateLevelNone, MsoAnimTriggerWithPrevious);
            }
            playEffect.Timing.TriggerType = MsoAnimTriggerWithPrevious;
            playEffect.Timing.TriggerDelayTime = 0;
            playEffect.Timing.Duration = lengthMs / 1000.0;

            if (barEffect == null)
            {
                barEffect = sequence.AddEffect(
                    gradientBar, MsoAnimEffectFly, MsoAnimateLevelNone, MsoAnimTriggerAfterPrevious);
            }
            barEffect.Timing.TriggerType = MsoAnimTriggerAfterPrevious;
            barEffect.Timing.TriggerDelayTime = 0;
            barEffect.Timing.Duration = GradientFlyInSeconds;
        }

        /// <summary>
        /// Shapes other than the video and the bar that carry animation. This workflow owns the
        /// slide's timing, so it stops rather than quietly rebuilding somebody else's animation.
        /// </summary>
        internal static List<string> ForeignAnimatedShapes(dynamic slide, dynamic video, dynamic gradientBar)
        {
            int videoId = (int)video.Id;
            int barId = gradientBar == null ? -1 : (int)gradientBar.Id;

            var names = new List<string>();
            foreach (var effect in Effects(slide))
            {
                int id = ShapeIdOf(effect);
                if (id == videoId || id == barId) continue;
                string name;
                try { name = (string)effect.Shape.Name; }
                catch { name = "(unnamed shape)"; }
                if (!names.Contains(name)) names.Add(name);
            }
            return names;
        }

        // --- transition ---

        /// <summary>
        /// Fade, 0.7 s. The bar fades away before the next piece plays, and it signals the jump
        /// in time when skipping back and forth. Deliberately not None.
        /// </summary>
        internal static void ApplyFadeTransition(dynamic slide)
        {
            dynamic transition = slide.SlideShowTransition;

            // Clear it first. A duplicated slide already carries the source slide's Fade, so
            // setting the effect it already has is a no-op and the slide keeps whatever
            // transition XML it inherited -- including the odd namespace placement and the
            // `<mc:Fallback xmlns="">` that came from the original deck. Going through None
            // makes PowerPoint write the block itself, so our output is byte-identical to a
            // Fade applied by hand from the Transitions tab.
            transition.EntryEffect = PpEffectNone;
            transition.EntryEffect = PpEffectFadeSmoothly;
            transition.Duration = FadeSeconds;
            transition.AdvanceOnClick = MsoTrue;
        }

        // --- notes ---

        private static dynamic NotesBody(dynamic slide)
        {
            dynamic shapes = slide.NotesPage.Shapes;
            int count = (int)shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic shape = shapes[i];
                try
                {
                    if ((int)shape.PlaceholderFormat.Type != PpPlaceholderBody) continue;
                    if ((int)shape.HasTextFrame != MsoTrue) continue;
                    return shape;
                }
                catch { /* not a placeholder that can be written to */ }
            }
            return null;
        }

        internal static string GetNotes(dynamic slide)
        {
            dynamic body = NotesBody(slide);
            if (body == null) return string.Empty;
            try { return (string)body.TextFrame.TextRange.Text; }
            catch { return string.Empty; }
        }

        internal static void SetNotes(dynamic slide, string text)
        {
            dynamic body = NotesBody(slide);
            if (body == null) return;
            try { body.TextFrame.TextRange.Text = text; }
            catch (Exception ex) { Log.Error("SetNotes", ex); }
        }
    }

    /// <summary>A problem worth showing in plain words, rather than as a stack trace.</summary>
    internal class CommandException : Exception
    {
        internal CommandException(string message) : base(message) { }
    }
}
