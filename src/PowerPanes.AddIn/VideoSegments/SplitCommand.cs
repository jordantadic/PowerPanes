using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace PowerPanes.AddIn.VideoSegments
{
    /// <summary>
    /// Split: turn one bookmarked video slide into one slide per segment.
    /// The rules were tested by hand in PowerPoint.
    /// </summary>
    internal static class SplitCommand
    {
        /// <summary>Runs Split on the active slide and returns the report to show.</summary>
        internal static string Run(dynamic app)
        {
            dynamic slide = Ppt.ActiveSlide(app);
            dynamic presentation = slide.Parent;

            dynamic video = Ppt.FindSingleVideo(slide);
            dynamic mediaFormat = video.MediaFormat;

            int fullDurationMs = (int)mediaFormat.Length;
            if (fullDurationMs <= 0)
                throw new CommandException(
                    "PowerPoint reports no length for this video, so there is nothing to measure chapters against.");

            int segStart = (int)mediaFormat.StartPoint;
            int segEnd = (int)mediaFormat.EndPoint;
            if (segEnd <= segStart || segEnd > fullDurationMs) segEnd = fullDurationMs;

            // This workflow owns the slide's timing, so refuse rather than rebuild over
            // animation somebody put on other shapes.
            dynamic existingBar = Ppt.FindShapeByName(slide, Ppt.GradientBarName);
            List<string> foreign = Ppt.ForeignAnimatedShapes(slide, video, existingBar);
            if (foreign.Count > 0)
                throw new CommandException(
                    "This slide has animation on " + Describe(foreign) + ". Split rebuilds the whole slide's "
                    + "timing, so it would throw that away. Remove those animations first, or ask for help "
                    + "making Split keep them.");

            List<double> bookmarks = Ppt.BookmarkPositions(mediaFormat);
            if (bookmarks.Count == 0)
                throw new CommandException(
                    "This video has no bookmarks, so there is nothing to split at.\n\n"
                    + "Add your pause points first: select the video, then Playback > Add Bookmark "
                    + "at each point where you want to stop.");

            List<int> cuts = SegmentMath.CutPoints(bookmarks, segStart, segEnd);
            int ignored = bookmarks.Count - cuts.Count;

            if (cuts.Count == 0)
                throw new CommandException(
                    "None of this video's " + bookmarks.Count + " bookmark(s) can be used as a pause point.\n\n"
                    + "A bookmark in the last second of the video is treated as an end marker rather than a "
                    + "pause, and bookmarks outside the trimmed part of the video are ignored.");

            List<Segment> segments = SegmentMath.Split(segStart, segEnd, cuts);

            // One undo entry for the whole command, so Ctrl+Z puts the deck back.
            try { app.StartNewUndoEntry(); } catch { /* not fatal */ }

            // Duplicate first: the copies share the embedded video rather than copying it.
            var slides = new List<dynamic> { slide };
            dynamic previous = slide;
            for (int i = 1; i < segments.Count; i++)
            {
                previous = previous.Duplicate()[1];
                slides.Add(previous);
            }

            int firstSlideNumber = (int)slides[0].SlideIndex;
            var report = new StringBuilder();

            for (int i = 0; i < segments.Count; i++)
            {
                Segment segment = segments[i];
                dynamic current = slides[i];
                dynamic currentVideo = Ppt.FindSingleVideo(current);
                dynamic currentMedia = currentVideo.MediaFormat;

                // Segment 1 starts where the slide already started, so its poster is already
                // the right frame -- and it may be one that was chosen deliberately.
                bool setPoster = segment.StartMs != segStart;
                Ppt.SetSegment(currentMedia, fullDurationMs, segment, setPoster);

                Ppt.ClearBookmarks(currentMedia);

                dynamic bar = Ppt.EnsureGradientBar(current, presentation);
                Ppt.ApplySegmentTiming(current, currentVideo, bar, segment.LengthMs);

                // The first segment keeps whatever transition the presenter chose.
                if (i > 0)
                {
                    Ppt.ApplyFadeTransition(current);
                    Ppt.SetNotes(current, SegmentMath.PlaceholderNote(i + 1, segment));
                }

                report.AppendLine(
                    "Slide " + (int)current.SlideIndex + "   " + segment
                    + "   (" + (segment.LengthMs / 1000.0).ToString("0.0") + " s)"
                    + (i == 0 ? "   transition and notes kept" : "   Fade 0.7 s, placeholder notes"));
            }

            var summary = new StringBuilder();
            summary.AppendLine("Split into " + segments.Count + " chapters, on slides "
                               + firstSlideNumber + " to " + (firstSlideNumber + segments.Count - 1) + ".");
            summary.AppendLine();
            summary.Append(report);
            summary.AppendLine();

            if (ignored > 0)
                summary.AppendLine(ignored + " bookmark(s) were not used as pause points: a bookmark within "
                                   + "a second of the end is an end marker, not a pause.");

            List<Segment> shortOnes = SegmentMath.ShortSegments(segments);
            if (shortOnes.Count > 0)
                summary.AppendLine("Worth a look: " + shortOnes.Count + " chapter(s) are under half a second ("
                                   + string.Join(", ", shortOnes.Select(s => s.ToString()).ToArray())
                                   + "), which usually means a stray bookmark.");

            summary.AppendLine("Bookmarks were removed from the chapter slides, because the chapters replace them.");
            summary.AppendLine();
            summary.Append("Now test it in Slide Show, including going Back -- that is the part no script can judge.");

            return summary.ToString();
        }

        private static string Describe(List<string> names)
        {
            if (names.Count == 1) return "\"" + names[0] + "\"";
            return string.Join(", ", names.Select(n => "\"" + n + "\"").ToArray());
        }
    }
}
