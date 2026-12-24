using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace PowerPanes.AddIn.VideoSegments
{
    /// <summary>
    /// Merge: join consecutive segment slides of the same video back into one.
    /// This is how a pause point is removed -- select the slide before the pause and the slide
    /// after it, and the pause between them goes away.
    /// The rules were tested by hand in PowerPoint.
    /// </summary>
    internal static class MergeCommand
    {
        internal static string Run(dynamic app)
        {
            List<dynamic> slides = Ppt.SelectedSlides(app);

            if (slides.Count < 2)
                throw new CommandException(
                    "Select the slides you want to join together first -- at least two of them, "
                    + "next to each other, in the slide thumbnails down the left.\n\n"
                    + "To remove one pause point, select the slide before it and the slide after it.");

            // Consecutive, with nothing in between.
            for (int i = 1; i < slides.Count; i++)
            {
                if ((int)slides[i].SlideIndex != (int)slides[i - 1].SlideIndex + 1)
                    throw new CommandException(
                        "The selected slides are not next to each other (slides "
                        + string.Join(", ", slides.Select(s => ((int)s.SlideIndex).ToString()).ToArray())
                        + "). Merge joins a run of neighboring chapters, so select a block with no gaps.");
            }

            // One video each, and the same video throughout.
            var videos = new List<dynamic>();
            var formats = new List<dynamic>();
            foreach (var slide in slides)
            {
                dynamic video = Ppt.FindSingleVideo(slide);
                videos.Add(video);
                formats.Add(video.MediaFormat);
            }

            string fingerprint = Ppt.MediaFingerprint(formats[0]);
            for (int i = 1; i < formats.Count; i++)
            {
                string other = Ppt.MediaFingerprint(formats[i]);
                if (other != fingerprint)
                    throw new CommandException(
                        "Slide " + (int)slides[i].SlideIndex + " holds a different video from slide "
                        + (int)slides[0].SlideIndex + ". Merge only joins pieces of the same video.");
            }

            // The segments have to touch, or merging would invent footage that was cut out.
            var segments = new List<Segment>();
            foreach (var format in formats)
            {
                int start = (int)format.StartPoint;
                int end = (int)format.EndPoint;
                segments.Add(new Segment(start, end));
            }
            for (int i = 1; i < segments.Count; i++)
            {
                if (!SegmentMath.Touches(segments[i - 1], segments[i]))
                    throw new CommandException(
                        "Slides " + (int)slides[i - 1].SlideIndex + " and " + (int)slides[i].SlideIndex
                        + " do not join up: the first ends at " + SegmentMath.Mmss(segments[i - 1].EndMs)
                        + " and the next starts at " + SegmentMath.Mmss(segments[i].StartMs) + ".\n\n"
                        + "Merging them would quietly skip or repeat the footage in between.");
            }

            // This workflow owns the slide's timing, and the later slides are about to be
            // deleted, so refuse rather than throw away animation somebody added.
            for (int i = 0; i < slides.Count; i++)
            {
                dynamic bar = Ppt.FindShapeByName(slides[i], Ppt.GradientBarName);
                List<string> foreign = Ppt.ForeignAnimatedShapes(slides[i], videos[i], bar);
                if (foreign.Count > 0)
                    throw new CommandException(
                        "Slide " + (int)slides[i].SlideIndex + " has animation on "
                        + string.Join(", ", foreign.Select(n => "\"" + n + "\"").ToArray())
                        + ". Merge rebuilds the timing and deletes the later slides, so that "
                        + "animation would be lost. Remove it first if you do not need it.");
            }

            var merged = new Segment(segments[0].StartMs, segments[segments.Count - 1].EndMs);
            int firstIndex = (int)slides[0].SlideIndex;
            int removedCount = slides.Count - 1;

            // Gather the notes before anything is deleted.
            string notes = BuildNotes(slides);

            try { app.StartNewUndoEntry(); } catch { /* not fatal */ }

            dynamic keeper = slides[0];
            dynamic keeperVideo = videos[0];
            dynamic keeperFormat = formats[0];

            // Only the end moves. The start, and therefore the poster frame, is unchanged,
            // and the first slide keeps whatever transition the presenter chose.
            keeperFormat.EndPoint = merged.EndMs;

            dynamic gradientBar = Ppt.EnsureGradientBar(keeper, keeper.Parent);
            Ppt.ApplySegmentTiming(keeper, keeperVideo, gradientBar, merged.LengthMs);
            Ppt.SetNotes(keeper, notes);

            // Delete from the back so the indexes of the ones still to go do not shift.
            for (int i = slides.Count - 1; i >= 1; i--) slides[i].Delete();

            var report = new StringBuilder();
            report.AppendLine("Joined " + slides.Count + " slides into slide " + firstIndex + ".");
            report.AppendLine();
            report.AppendLine("Slide " + firstIndex + "   " + merged
                              + "   (" + (merged.LengthMs / 1000.0).ToString("0.0") + " s)");
            report.AppendLine();
            report.AppendLine(removedCount == 1
                ? "1 slide was removed, so the slides after it have moved up a number."
                : removedCount + " slides were removed, so the slides after them have moved up "
                  + removedCount + " numbers.");
            report.AppendLine("Its transition and poster frame are unchanged, and the notes were "
                              + "joined in order.");
            report.AppendLine();
            report.Append("Now test it in Slide Show, including going Back.");
            return report.ToString();
        }

        /// <summary>
        /// The kept slide's notes, then each following slide's, separated by a blank line.
        /// Placeholder lines are dropped: they are prompts for the presenter to replace, not
        /// content, and carrying them forward would bury the real notes in boilerplate.
        /// </summary>
        private static string BuildNotes(List<dynamic> slides)
        {
            var blocks = new List<string>();
            foreach (var slide in slides)
            {
                string text = Ppt.GetNotes(slide);
                if (string.IsNullOrEmpty(text)) continue;

                var kept = text
                    .Replace("\r\n", "\r")
                    .Split('\r', '\n')
                    .Where(line => !SegmentMath.IsPlaceholderNote(line))
                    .ToArray();

                string block = string.Join("\r", kept).Trim();
                if (block.Length > 0) blocks.Add(block);
            }
            return string.Join("\r\r", blocks.ToArray());
        }
    }
}
