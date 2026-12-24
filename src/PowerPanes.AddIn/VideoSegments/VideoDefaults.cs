using System;
using System.Collections.Generic;
using System.Windows.Forms;
using PowerPanes.AddIn.Panes;

namespace PowerPanes.AddIn.VideoSegments
{
    /// <summary>
    /// What a video should be the moment it lands on a slide: silent, and playing by
    /// itself.
    ///
    /// POWERPOINT HAS NO SHAPE-INSERTED EVENT. There is no OnShapeAdd, nothing on
    /// Presentation, and WindowSelectionChange only says the selection moved -- so
    /// "upon insertion" has to be noticed rather than subscribed to. This watches instead,
    /// which is why the next paragraph matters more than the rest of the file.
    ///
    /// A VIDEO IS NEW ONLY IF IT WAS NOT THERE BEFORE, AND THAT NEEDS A BASELINE. The
    /// obvious shape -- remember which videos we have already handled -- is wrong in the
    /// one case that matters most: opening an existing deck, where every video is unseen
    /// and would be muted and re-triggered the first time the owner clicked it. Finished
    /// decks already have deliberate volume and timing on their videos, and silently
    /// rewriting that is far worse than doing nothing. So the FIRST time a presentation is
    /// seen, every video already in it is recorded as known, and only something that shows
    /// up afterwards counts as inserted.
    ///
    /// IT NEVER TOUCHES A VIDEO TWICE. Once handled, a video is known, so turning the
    /// volume back up or changing Start sticks -- these are defaults, not enforcement.
    ///
    /// IT BRIEFLY DID, AND THAT WAS A WRONG FIX FOR A MISREAD LOG. Between 05cf0bd and
    /// this change the class kept a just-inserted video normalized for ten seconds,
    /// because the owner reported the Pause surviving and the log showed nothing had been
    /// removed. That was read as a race -- PowerPoint writing the timeline after the shape
    /// existed -- and it was simply wrong: the Pause is in an InteractiveSequence from the
    /// first instant, and the window spent ten seconds re-reading an empty MainSequence.
    /// See <see cref="MediaPause"/>, which holds the measurement. The window is gone,
    /// because a mechanism that cannot work is worse than none: it looks like a defense.
    /// </summary>
    internal class VideoDefaults : IDisposable
    {
        private const int MediaShapeType = 16;      // msoMedia
        private const int MovieMediaType = 3;       // ppMediaTypeMovie

        /// <summary>
        /// Slower than the panes poll on purpose. This exists to catch an insertion, and
        /// an insertion is a human action -- half a second after it is still "upon
        /// insertion", and the object model reads this does are not free.
        /// </summary>
        private const int Interval = 500;

        private readonly dynamic _application;
        private readonly Timer _poll;

        /// <summary>Videos we have already accounted for, as presentation|slide|shape.</summary>
        private readonly HashSet<string> _known = new HashSet<string>();

        /// <summary>Presentations whose existing videos have been recorded as known.</summary>
        private readonly HashSet<string> _baselined = new HashSet<string>();

        internal VideoDefaults(dynamic application)
        {
            _application = application;
            _poll = new Timer { Interval = Interval };
            _poll.Tick += delegate { Tick(); };
            _poll.Start();
            Log.Write("watching for inserted videos");
        }

        internal void Suspend(bool suspended)
        {
            if (suspended) _poll.Stop(); else _poll.Start();
        }

        private void Tick()
        {
            // NOT WHILE A MOUSE BUTTON IS DOWN -- see Mouse.Busy. Dropping a video onto a
            // slide from Explorer ends with the button coming up, so nothing is missed by
            // waiting for the next tick.
            if (Mouse.Busy("the inserted-video watch")) return;

            try { Scan(); }
            catch (Exception ex) { Log.Write("watching for inserted videos: " + ex.Message); }
        }

        private void Scan()
        {
            if (!Settings.Read(Settings.MuteNewVideos, true)
                && !Settings.Read(Settings.AutoPlayNewVideos, true)) return;

            dynamic window;
            try { window = _application.ActiveWindow; }
            catch { return; }                       // the start screen, or a show running
            if (window == null) return;

            dynamic presentation;
            try { presentation = window.Presentation; }
            catch { return; }
            if (presentation == null) return;

            // FullName, falling back to Name. An unsaved deck has no path, and whether
            // FullName then answers "Presentation1" or an empty string is not worth
            // assuming -- a presentation with no key at all would never be baselined, so
            // every video in it would read as inserted.
            string deck = null;
            try { deck = (string)presentation.FullName; }
            catch { }
            if (string.IsNullOrEmpty(deck))
            {
                try { deck = (string)presentation.Name; }
                catch { return; }
            }
            if (string.IsNullOrEmpty(deck)) return;

            if (!_baselined.Contains(deck)) { Baseline(deck, presentation); return; }

            dynamic slide;
            try { slide = window.View.Slide; }
            catch { return; }
            if (slide == null) return;

            // ONLY THE SLIDE IN FRONT. An insertion always lands on it, and sweeping the
            // whole deck every half second would be a steady drip of COM calls for no
            // extra answer. The baseline above is what makes one slide enough.
            foreach (dynamic shape in Videos(slide))
            {
                string key = Key(deck, slide, shape);
                if (key == null || _known.Contains(key)) continue;
                _known.Add(key);
                Apply(key, slide, shape);
            }
        }

        /// <summary>
        /// Records every video already in a presentation, so none of them reads as new.
        ///
        /// It returns without scanning the active slide afterwards, deliberately: a video
        /// inserted in the same half-second as the baseline would be recorded as existing,
        /// which is the safe way round. The alternative mutes somebody's deck.
        /// </summary>
        private void Baseline(string deck, dynamic presentation)
        {
            int found = 0;
            try
            {
                int slides = (int)presentation.Slides.Count;
                for (int i = 1; i <= slides; i++)
                {
                    dynamic slide = presentation.Slides[i];
                    foreach (dynamic shape in Videos(slide))
                    {
                        string key = Key(deck, slide, shape);
                        if (key != null && _known.Add(key)) found++;
                    }
                }
            }
            catch (Exception ex)
            {
                // A baseline that did not finish must NOT be marked done: a partial one
                // would leave the unscanned slides' videos looking inserted.
                Log.Write("could not baseline the videos in " + deck + ": " + ex.Message);
                return;
            }

            _baselined.Add(deck);
            Log.Write("baselined " + found + " existing video(s) in " + deck);
        }

        private static IEnumerable<dynamic> Videos(dynamic slide)
        {
            var found = new List<dynamic>();
            try
            {
                int count = (int)slide.Shapes.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic shape = slide.Shapes[i];
                    int type;
                    if (!Om.TryInt(delegate { return shape.Type; }, out type)) continue;
                    if (type != MediaShapeType) continue;
                    int media;
                    if (!Om.TryInt(delegate { return shape.MediaType; }, out media)) continue;
                    if (media != MovieMediaType) continue;
                    found.Add(shape);
                }
            }
            catch (Exception ex) { Log.Write("reading a slide's videos: " + ex.Message); }
            return found;
        }

        /// <summary>
        /// SlideID, not SlideIndex. An index moves when a slide is added above it -- and
        /// Split at Bookmarks adds a great many -- which would make every video on every
        /// slide after the split look brand new. SlideID does not move.
        /// </summary>
        private static string Key(string deck, dynamic slide, dynamic shape)
        {
            int slideId, shapeId;
            if (!Om.TryInt(delegate { return slide.SlideID; }, out slideId)) return null;
            if (!Om.TryInt(delegate { return shape.Id; }, out shapeId)) return null;
            return deck + "|" + slideId + "|" + shapeId;
        }

        private void Apply(string key, dynamic slide, dynamic shape)
        {
            string name = "a video";
            try { name = (string)shape.Name; } catch { }

            if (Settings.Read(Settings.MuteNewVideos, true)) Mute(shape, name);
            if (!Settings.Read(Settings.AutoPlayNewVideos, true)) return;

            Normalize(slide, shape, name);
        }

        /// <summary>
        /// Muted is the right property and Volume is the fallback.
        ///
        /// MediaFormat arrived in PowerPoint 2013 and this add-in carries no Office interop
        /// reference, so every call here is late-bound and a missing member answers with an
        /// exception rather than a compile error. Volume = 0 is not the same thing as muted
        /// -- the Playback tab would show the slider at the bottom rather than the Mute
        /// button lit -- but it is silent, which is what was asked for, and it beats
        /// failing.
        /// </summary>
        private static void Mute(dynamic shape, string name)
        {
            try
            {
                shape.MediaFormat.Muted = Motion.MsoTrue;
                Log.Write("muted the inserted video " + name);
                return;
            }
            catch (Exception ex) { Log.Write("MediaFormat.Muted refused: " + ex.Message); }

            try
            {
                shape.MediaFormat.Volume = 0f;
                Log.Write("silenced the inserted video " + name + " by volume");
            }
            catch (Exception ex) { Log.Write("could not silence " + name + ": " + ex.Message); }
        }

        /// <summary>
        /// Start After Previous, and nothing else on the shape.
        ///
        /// POWERPOINT'S OWN DEFAULT IS A PAIR -- a Play, and a Pause triggered by clicking
        /// the video itself -- and that Pause is what makes an autoplaying video stop dead
        /// at the first click of the build. **It is in an InteractiveSequence, not the main
        /// sequence**, which is why removing it needs <see cref="MediaPause"/> rather than
        /// the loop below; see that class for the measurement and for the wrong fix that
        /// came before it.
        ///
        /// Anything else of this shape's in the MAIN sequence is removed too, by
        /// elimination rather than by effect number. SAFE ONLY BECAUSE IT RUNS WITHIN HALF
        /// A SECOND OF INSERTION: the shape cannot yet carry an animation the owner put
        /// there. It must never be called on a video that has been on the slide for a
        /// while.
        ///
        /// Returns how many effects it removed, or -1 if the shape could not be read at all.
        /// </summary>
        private static int Normalize(dynamic slide, dynamic shape, string name)
        {
            try
            {
                int id = (int)shape.Id;
                int pauses = MediaPause.RemoveFrom(slide, id);
                dynamic sequence = slide.TimeLine.MainSequence;
                int count = (int)sequence.Count;

                dynamic play = null;
                var others = new List<dynamic>();
                for (int i = 1; i <= count; i++)
                {
                    dynamic effect = sequence[i];
                    int shapeId;
                    if (!Om.TryInt(delegate { return effect.Shape.Id; }, out shapeId)) continue;
                    if (shapeId != id) continue;

                    int type;
                    if (Om.TryInt(delegate { return effect.EffectType; }, out type)
                        && type == Motion.EffectMediaPlay && play == null) play = effect;
                    else others.Add(effect);
                }

                foreach (dynamic extra in others)
                {
                    try { extra.Delete(); }
                    catch (Exception ex) { Log.Write("could not delete an effect on " + name + ": " + ex.Message); }
                }

                if (play == null)
                {
                    sequence.AddEffect(shape, Motion.EffectMediaPlay, 0, Motion.TriggerAfterPrevious);
                }
                else
                {
                    // Only written when it differs. A settling pass runs twenty times, and
                    // twenty identical writes to somebody's video is twenty chances for
                    // something to go wrong in exchange for nothing.
                    int trigger;
                    if (!Om.TryInt(delegate { return play.Timing.TriggerType; }, out trigger)
                        || trigger != Motion.TriggerAfterPrevious)
                        play.Timing.TriggerType = Motion.TriggerAfterPrevious;
                }

                // THE COUNTS ARE IN THE LINE ON PURPOSE. The previous version only said
                // how many it removed when it removed any, and reading that silence as
                // "nothing there yet" rather than "nothing there" is what sent a whole fix
                // in the wrong direction. Zero is now written down as zero.
                Log.Write("set the inserted video " + name + " to play after previous; removed "
                          + pauses + " click-to-pause effect(s) and " + others.Count
                          + " other effect(s) PowerPoint added with it");
                return pauses + others.Count;
            }
            catch (Exception ex)
            {
                Log.Error("setting the inserted video to autoplay", ex);
                return -1;
            }
        }

        public void Dispose()
        {
            try { _poll.Stop(); _poll.Dispose(); } catch { }
        }
    }
}
