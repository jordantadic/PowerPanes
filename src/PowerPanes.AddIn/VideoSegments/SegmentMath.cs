using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace PowerPanes.AddIn.VideoSegments
{
    /// <summary>One piece of a video: absolute milliseconds into the untrimmed file.</summary>
    public struct Segment
    {
        public int StartMs;
        public int EndMs;

        public Segment(int startMs, int endMs) { StartMs = startMs; EndMs = endMs; }
        public int LengthMs { get { return EndMs - StartMs; } }
        public override string ToString()
        {
            return SegmentMath.Mmss(StartMs) + "-" + SegmentMath.Mmss(EndMs);
        }
    }

    /// <summary>
    /// The arithmetic behind Split and Merge. No PowerPoint here on purpose: these are the
    /// rules that were tested by hand, so they are worth being able to check without a deck open.
    /// </summary>
    public static class SegmentMath
    {
        /// <summary>A bookmark this close to the end is an end marker, not a pause point.</summary>
        public const int EndBookmarkToleranceMs = 1000;

        /// <summary>Shorter than this and a segment is almost certainly a stray bookmark.</summary>
        public const int ShortSegmentWarningMs = 500;

        /// <summary>
        /// Cut points inside the segment [segStartMs, segEndMs], from raw bookmark positions.
        /// Bookmarks on or outside the boundaries are ignored, as is anything within
        /// <see cref="EndBookmarkToleranceMs"/> of the end. Sorted, de-duplicated, whole ms.
        /// </summary>
        public static List<int> CutPoints(IEnumerable<double> bookmarkTimes, int segStartMs, int segEndMs)
        {
            if (bookmarkTimes == null) return new List<int>();

            int lastUsable = segEndMs - EndBookmarkToleranceMs;

            return bookmarkTimes
                .Select(t => (int)Math.Round(t))
                .Where(t => t > segStartMs && t < segEndMs && t <= lastUsable)
                .Distinct()
                .OrderBy(t => t)
                .ToList();
        }

        /// <summary>Divide [segStartMs, segEndMs] at each cut point. One cut gives two segments.</summary>
        public static List<Segment> Split(int segStartMs, int segEndMs, IList<int> cutPoints)
        {
            if (segEndMs <= segStartMs)
                throw new ArgumentException("The segment ends before it starts.");

            var bounds = new List<int> { segStartMs };
            if (cutPoints != null) bounds.AddRange(cutPoints.OrderBy(c => c));
            bounds.Add(segEndMs);

            var result = new List<Segment>();
            for (int i = 0; i < bounds.Count - 1; i++)
                result.Add(new Segment(bounds[i], bounds[i + 1]));
            return result;
        }

        /// <summary>Chapters shorter than <see cref="ShortSegmentWarningMs"/>, for reporting.</summary>
        public static List<Segment> ShortSegments(IEnumerable<Segment> segments)
        {
            return segments.Where(s => s.LengthMs < ShortSegmentWarningMs).ToList();
        }

        /// <summary>Merging needs consecutive segments that touch. Tolerance matches the workflow doc.</summary>
        public const int TouchToleranceMs = 5;

        public static bool Touches(Segment left, Segment right)
        {
            return Math.Abs(left.EndMs - right.StartMs) <= TouchToleranceMs;
        }

        /// <summary>Times are shown to people as m:ss.s, e.g. 1:52.7.</summary>
        public static string Mmss(double ms)
        {
            if (ms < 0) ms = 0;
            double totalSeconds = ms / 1000.0;
            int minutes = (int)(totalSeconds / 60);
            double seconds = totalSeconds - (minutes * 60);
            return string.Format(CultureInfo.InvariantCulture, "{0}:{1:00.0}", minutes, seconds);
        }

        /// <summary>
        /// The placeholder note a presenter replaces, e.g. "Chapter 2 (0:02.9-0:09.4)".
        ///
        /// THE WORD IS "CHAPTER" (owner, 2026-12-01): "the resulting segments of videos
        /// we're left with after splitting with PowerPause should be referred to as
        /// Chapters". Only the words he reads changed -- the class is still SegmentMath
        /// and the namespace is still VideoSegments, because renaming identifiers to
        /// follow a label is churn, and this project has already renamed this one twice.
        /// </summary>
        public static string PlaceholderNote(int chapterNumber, Segment segment)
        {
            return "Chapter " + chapterNumber + " (" + Mmss(segment.StartMs) + "-" + Mmss(segment.EndMs) + ")";
        }

        /// <summary>
        /// BOTH WORDS ARE RECOGNIZED, AND THAT IS NOT TIDINESS. Merge finds the notes it
        /// should join by this test, so a decks split before 2026-12-01 says "Segment 3
        /// (...)" and would stop being recognized the moment the word changed -- its notes
        /// would be treated as the presenter's own writing and kept verbatim through a
        /// merge. Writing one word and reading two costs a line and loses nothing.
        /// </summary>
        public static bool IsPlaceholderNote(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            string trimmed = text.TrimStart();
            return (trimmed.StartsWith("Chapter ", StringComparison.OrdinalIgnoreCase)
                    || trimmed.StartsWith("Segment ", StringComparison.OrdinalIgnoreCase))
                && text.Contains("(") && text.Contains(")");
        }
    }
}
