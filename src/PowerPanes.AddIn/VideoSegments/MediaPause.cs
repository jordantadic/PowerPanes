using System;
using PowerPanes.AddIn.Panes;

namespace PowerPanes.AddIn.VideoSegments
{
    /// <summary>
    /// Finding and removing the Pause effect PowerPoint pairs with every video.
    ///
    /// THE PAUSE IS NOT IN THE MAIN SEQUENCE, AND THAT WAS THE WHOLE BUG. MEASURED
    /// 2026-11-30 by inserting a real video into a windowless presentation and reading the
    /// slide's timeline back: the moment the shape exists there is one
    /// InteractiveSequence holding one effect, EffectType 84, triggered by a click on the
    /// video itself. MainSequence.Count is zero, and stays zero.
    ///
    /// THE PREVIOUS FIX WAS A TEN-SECOND WINDOW AND IT COULD NEVER HAVE WORKED. It was
    /// built on reading the owner's log, where "set the inserted video ... to play after
    /// previous" appeared with no "and removed N effect(s)" suffix -- correctly proving
    /// that nothing had been removed, and then wrongly explaining it as a race in which
    /// PowerPoint had not written the timeline yet. The same evidence fits "not here yet"
    /// and "not here at all", and the second one was true. **A log line that rules
    /// something out does not choose between what is left**; that needed the measurement,
    /// which took five minutes and should have come first.
    ///
    /// WHY A CLICK-TRIGGERED PAUSE RUINS A FULL-SLIDE VIDEO. The trigger is the video
    /// shape, so on a video that fills the slide EVERY click is a click on it: the first
    /// click of the build pauses the film instead of advancing. The owner's own summary is
    /// the right one -- there is no point pausing something you cannot resume in the same
    /// gesture, so the Pause should simply not be there.
    /// </summary>
    internal static class MediaPause
    {
        /// <summary>Every shape on the slide, rather than one particular video.</summary>
        internal const int AnyShape = -1;

        /// <summary>
        /// Removes this slide's media Pause effects and says how many went.
        ///
        /// INTERACTIVE SEQUENCES ARE SWEPT BACKWARDS, and their count is re-read rather
        /// than cached, because deleting the last effect in a trigger group takes the
        /// group with it -- measured: one sequence holding one Pause became zero
        /// sequences. Going forwards over a collection that shrinks underneath you skips
        /// entries, which here would mean leaving a Pause behind on a slide the owner was
        /// told had been cleaned.
        ///
        /// MainSequence is swept too. Nothing has ever been seen there, but a Pause put
        /// there by hand is the same unwanted thing, and looking costs one more pass over
        /// a list that is already in memory.
        /// </summary>
        internal static int RemoveFrom(dynamic slide, int shapeId)
        {
            return RemoveFrom(slide, shapeId, true);
        }

        /// <summary>
        /// COUNTING AND REMOVING ARE THE SAME WALK, deliberately. The deck-wide button
        /// tells the owner how many pauses it is about to delete and from how many slides,
        /// and a count produced by different code from the deletion is a count that can
        /// disagree with it. <paramref name="remove"/> false makes this a dry run.
        /// </summary>
        internal static int RemoveFrom(dynamic slide, int shapeId, bool remove)
        {
            int removed = 0;
            try
            {
                dynamic timeline = slide.TimeLine;

                int sequences;
                if (Om.TryInt(delegate { return timeline.InteractiveSequences.Count; }, out sequences))
                {
                    for (int s = sequences; s >= 1; s--)
                    {
                        dynamic sequence;
                        try { sequence = timeline.InteractiveSequences[s]; }
                        catch { continue; }
                        removed += Sweep(sequence, shapeId, remove);
                    }
                }

                removed += Sweep(timeline.MainSequence, shapeId, remove);
            }
            catch (Exception ex) { Log.Write("looking for media pauses on a slide: " + ex.Message); }
            return removed;
        }

        /// <summary>
        /// The whole deck. <paramref name="slidesTouched"/> is reported separately because
        /// "12 pauses on 12 slides" and "12 pauses on one slide" are different enough
        /// answers that collapsing them would hide a surprise.
        /// </summary>
        internal static int RemoveFromPresentation(dynamic presentation, out int slidesTouched)
        {
            return RemoveFromPresentation(presentation, true, out slidesTouched);
        }

        internal static int RemoveFromPresentation(dynamic presentation, bool remove,
                                                   out int slidesTouched)
        {
            slidesTouched = 0;
            int removed = 0;
            try
            {
                int count;
                if (!Om.TryInt(delegate { return presentation.Slides.Count; }, out count)) return 0;
                for (int i = 1; i <= count; i++)
                {
                    dynamic slide;
                    try { slide = presentation.Slides[i]; }
                    catch { continue; }
                    int n = RemoveFrom(slide, AnyShape, remove);
                    if (n > 0) { removed += n; slidesTouched++; }
                }
            }
            catch (Exception ex) { Log.Write("removing the deck's media pauses: " + ex.Message); }
            return removed;
        }

        private static int Sweep(dynamic sequence, int shapeId, bool remove)
        {
            int removed = 0;
            int count;
            if (!Om.TryInt(delegate { return sequence.Count; }, out count)) return 0;

            for (int i = count; i >= 1; i--)
            {
                dynamic effect;
                try { effect = sequence[i]; }
                catch { continue; }

                int type;
                if (!Om.TryInt(delegate { return effect.EffectType; }, out type)) continue;
                if (type != Motion.EffectMediaPause) continue;

                if (shapeId != AnyShape)
                {
                    int id;
                    if (!Om.TryInt(delegate { return effect.Shape.Id; }, out id)) continue;
                    if (id != shapeId) continue;
                }

                if (!remove) { removed++; continue; }
                try { effect.Delete(); removed++; }
                catch (Exception ex) { Log.Write("could not delete a media pause: " + ex.Message); }
            }
            return removed;
        }
    }
}
