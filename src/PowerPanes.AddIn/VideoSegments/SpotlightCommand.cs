using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;
using PowerPanes.AddIn.Panes;

namespace PowerPanes.AddIn.VideoSegments
{
    /// <summary>
    /// Spotlight: the half-black sheet with a hole in it that lands on a paused video and
    /// points at the one thing being talked about.
    ///
    /// ## What it is, measured from the owner's own deck
    ///
    /// An example deck, read on 2026-12-02: five slides, one
    /// chapter of the same video on each, and on slides 1 to 4 a shape named `Spotlight`
    /// sitting at the front of the z-order. Each one is a single freeform with TWO
    /// subpaths -- an outer rectangle the size of the slide, and an inner rounded
    /// rectangle that is the hole -- filled black at 50% with no outline, fading in right
    /// after the video's play effect. Slide 5 has none, because nothing follows it.
    ///
    /// ## THE TRICKY PART, AND WHY IT IS NOT TRICKY
    ///
    /// The owner: "the spotlights shape and position is dependent on the first frame of
    /// the video on the following slide since that's what will be displayed when the video
    /// ends." That is exactly right, and it falls out of how PowerPause splits a video.
    /// Each slide holds one chapter, and <see cref="Ppt.SetSegment"/> sets each slide's
    /// POSTER frame to its own chapter's first frame. So the frame frozen on screen when
    /// slide N finishes playing is the first frame of chapter N+1 -- which is the poster
    /// frame of slide N+1, and a slide export renders a video as its poster frame.
    /// Verified against the example deck: exporting slide 2 produced the full
    /// recorded screen, with slide 2's own spotlight hole in it.
    ///
    /// So the aim can be shown rather than guessed at, which is what the two presses are:
    ///
    /// 1. POSITION puts the next chapter's opening frame on this slide as a temporary
    ///    backdrop and drops an orange shape on it to be dragged into place.
    /// 2. PRODUCE takes the backdrop away, subtracts that shape from a full-slide
    ///    rectangle, and animates the result.
    ///
    /// ## Why the shape is the presenter's and not ours
    ///
    /// The owner: "I would like the user to be guided through creating the shape where
    /// they want it, but I think you can do the rest." Where the spotlight goes is a
    /// judgement about what matters in a frame, and nothing here can make it. Everything
    /// AFTER that judgement is mechanical and is the part worth automating -- the subtract,
    /// the 50% black, the missing outline, the z-order and the Fade timing are five things
    /// to get right by hand every time, and getting any one of them wrong is invisible
    /// until the deck is presented.
    ///
    /// He said the shape is "usually always derived from a rounded rectangle", so Position
    /// arms one -- but PRODUCE DOES NOT CARE WHAT IT IS. It subtracts whatever shape is
    /// there, so Edit Points on the rounded rectangle, or any other shape selected
    /// instead, works without a second code path.
    /// </summary>
    /// <summary>What Position Spotlight did, for the pane to word its next-step tip.</summary>
    internal sealed class SpotlightAim
    {
        internal string Report;

        /// <summary>The shape was placed on a mouse pointer found in the frame.</summary>
        internal bool OnPointer;

        /// <summary>A shape was already there and was left exactly where it was dragged.</summary>
        internal bool Reused;
    }

    internal static class SpotlightCommand
    {
        /// <summary>The finished overlay. Named as the owner's own deck names it.</summary>
        internal const string SpotlightName = "Spotlight";

        /// <summary>The frame being aimed at, which exists only between the two presses.</summary>
        internal const string GuideName = "Spotlight Guide";

        /// <summary>The shape the presenter drags. Also only alive between the presses.</summary>
        internal const string AimName = "Spotlight Aim";

        private const int MsoShapeRoundedRectangle = 5;     // MsoAutoShapeType
        private const int MsoAnimEffectFade = 10;           // writes presetID 10 / presetClass entr
        private const int MsoBringToFront = 0;              // MsoZOrderCmd
        private const int PpAlignCenter = 2;                // PpParagraphAlignment
        private const int PpAutoSizeNone = 0;               // PpAutoSize

        /// <summary>
        /// The starting shape: 2.5 inches square, at the owner's request.
        ///
        /// SQUARE IS THE REQUEST, NOT A ROUNDING OF IT. "Make its initial size 2.5 x 2.5 so
        /// that someone could easily turn it into a circle by dragging the yellow
        /// adjustment handle." A rounded rectangle's yellow handle sets the corner radius,
        /// and dragging it to the limit turns a SQUARE into a circle and anything else into
        /// a stadium -- so the starting proportions are what decide whether the circle is
        /// one drag away or a resize away.
        /// </summary>
        private const double AimSidePoints = 180.0;     // 2.5 in x 72 pt

        /// <summary>Orange at 25%, which is what the owner settled on after seeing 50%.</summary>
        private const double AimTransparency = 0.25;

        /// <summary>Black at half strength, which is what the example deck uses.</summary>
        private const double SpotlightTransparency = 0.5;

        /// <summary>The Fade, after the video. 0.5 s, measured from the example deck.</summary>
        private const double FadeInSeconds = 0.5;

        /// <summary>
        /// SHORTER THAN IT WAS, because the shape is now a third of the area it was. The
        /// old two-line sentence was written for a shape covering 42% of the slide; in a
        /// 2.5 inch square it would be five lines of 14pt and would bury the shape it is
        /// written on.
        /// </summary>
        private const string AimWords = "Position this over the area of focus";

        // ------------------------------------------------------------------ position

        /// <summary>
        /// Shows the frame this slide will be sitting on when its video stops, and arms a
        /// shape to aim with. Pressing it again refreshes the frame and keeps the shape
        /// where it was dragged to.
        /// </summary>
        internal static string Position(dynamic app) { return PositionAimed(app).Report; }

        /// <summary>
        /// The same press, with the one fact the pane needs to word its next-step tip:
        /// whether the shape was put on a mouse pointer or left in the middle.
        ///
        /// THE REPORT USED TO CARRY THIS IN PROSE, in a message box. The owner asked for
        /// the box to go ("I feel like the tooltips are good enough"), and the fact had to
        /// survive it -- knowing WHY the shape is where it is, is the difference between
        /// "check my aim" and "drag this from the middle".
        /// </summary>
        internal static SpotlightAim PositionAimed(dynamic app)
        {
            dynamic slide = Ppt.ActiveSlide(app);
            dynamic presentation = slide.Parent;

            if (Ppt.FindShapeByName(slide, SpotlightName) != null)
                throw new CommandException(
                    "This slide already has a Spotlight on it.\n\n"
                    + "Delete that shape first if you want to aim a new one -- there is no"
                    + " way to tell a finished spotlight back into the shape it was cut"
                    + " from, so this will not overwrite one.");

            double slideWidth = Convert.ToDouble(presentation.PageSetup.SlideWidth);
            double slideHeight = Convert.ToDouble(presentation.PageSetup.SlideHeight);

            try { app.StartNewUndoEntry(); } catch { /* not fatal */ }

            int here = (int)slide.SlideIndex;
            int total = (int)presentation.Slides.Count;

            // THE LAST SLIDE HAS NO NEXT CHAPTER, and that is a real case rather than an
            // error: the owner's example has no spotlight on its final slide for exactly
            // this reason. Aiming at this slide's own poster frame is the honest fallback
            // -- it is the wrong frame, but it is the same video in the same place, so it
            // is still worth something, and the report says which frame was used.
            bool fromNext = here < total;
            dynamic source = fromNext ? presentation.Slides[here + 1] : slide;

            string note;
            double pointerX = 0, pointerY = 0;
            dynamic guide = AddGuide(app, slide, source, slideWidth, slideHeight,
                                     out note, out pointerX, out pointerY);
            bool onPointer = pointerX >= 0;

            dynamic aim = Ppt.FindShapeByName(slide, AimName);
            bool reused = aim != null;
            if (!reused)
                aim = AddAim(slide, slideWidth, slideHeight,
                             onPointer ? pointerX : slideWidth / 2,
                             onPointer ? pointerY : slideHeight / 2);

            // The guide must sit above the video (whose own poster is the WRONG frame) and
            // below the shape being dragged. Front-most last, so two calls in this order.
            try { guide.ZOrder(MsoBringToFront); } catch { /* ordering is cosmetic here */ }
            try { aim.ZOrder(MsoBringToFront); } catch { }

            Show(app, slide);
            try { aim.Select(Ppt.MsoTrue); } catch { /* he can click it himself */ }

            var report = new StringBuilder();
            report.AppendLine(reused
                ? "Refreshed the frame behind your spotlight shape and left the shape alone."
                : "Ready to aim.");
            report.AppendLine();
            report.AppendLine(note);
            report.AppendLine();
            report.AppendLine(onPointer && !reused
                ? "The mouse pointer was found in that frame, so the orange shape is on it."
                  + " Check the aim, size it, and round its corners with the yellow handle."
                : "Drag the orange shape over what you want to show, size it, and round its"
                  + " corners with the yellow handle. Any other shape works too -- replace"
                  + " it and leave just the one selected.");
            report.AppendLine();
            report.Append("Then press Produce Spotlight. The frame behind it is temporary"
                          + " and goes away with that press.");
            Log.Write("Spotlight: aimed on slide " + here + " (" + note + ")");
            return new SpotlightAim
            {
                Report = report.ToString(),
                OnPointer = onPointer && !reused,
                Reused = reused
            };
        }

        /// <summary>
        /// Puts the frame that will be frozen on screen onto this slide as a picture.
        ///
        /// IT EXPORTS A COPY OF THE NEXT SLIDE, STRIPPED TO THE VIDEO -- not the next slide
        /// itself. The next slide carries its own spotlight and its own gradient bar, and
        /// those would be baked into the guide: he would be aiming at a frame that already
        /// had a hole in it. Measured on the example deck, which is where the problem
        /// showed up.
        /// </summary>
        private static dynamic AddGuide(dynamic app, dynamic slide, dynamic source,
                                        double slideWidth, double slideHeight, out string note,
                                        out double pointerX, out double pointerY)
        {
            pointerX = pointerY = -1;
            dynamic old = Ppt.FindShapeByName(slide, GuideName);
            if (old != null) try { old.Delete(); } catch { }

            bool same = (int)source.SlideIndex == (int)slide.SlideIndex;
            dynamic temp = source.Duplicate()[1];
            string path = Path.Combine(Path.GetTempPath(),
                "powerpanes-spotlight-" + Guid.NewGuid().ToString("N") + ".png");
            bool strippedToVideo = false;

            try
            {
                // Everything but the video goes, where there IS a video to keep.
                var keep = new List<dynamic>();
                foreach (var shape in Ppt.Shapes(temp))
                    if (Ppt.MediaTypeOf(shape) == Ppt.PpMediaTypeMovie) keep.Add(shape);

                if (keep.Count > 0)
                {
                    strippedToVideo = true;
                    foreach (var shape in Ppt.Shapes(temp))
                    {
                        if (Ppt.MediaTypeOf(shape) == Ppt.PpMediaTypeMovie) continue;
                        try { shape.Delete(); } catch { /* leave what will not go */ }
                    }
                }

                // Two points per point, so the guide is sharp on a high-DPI screen without
                // the file being enormous. It is thrown away in a minute either way.
                int pw = (int)Math.Min(1920, Math.Round(slideWidth * 2));
                int ph = (int)Math.Max(1, Math.Round(pw * slideHeight / Math.Max(1.0, slideWidth)));
                temp.Export(path, "PNG", pw, ph);

                // LOOK FOR THE POINTER INSIDE THE VIDEO AND NOWHERE ELSE. The export is a
                // whole slide; anything pointer-shaped in the slide's own artwork is not a
                // pointer somebody left on screen, and searching less is also faster.
                RectangleF where = VideoArea(keep, slideWidth, slideHeight);
                PointerHit hit = PointerFinder.Find(path, where);
                if (hit != null)
                {
                    // Image pixels back to slide points. The guide is laid full-bleed at
                    // 0,0, so the two are the same frame scaled by one number.
                    pointerX = hit.X * slideWidth / Math.Max(1, pw);
                    pointerY = hit.Y * slideHeight / Math.Max(1, ph);
                    Log.Write("Spotlight: " + hit + " -> " + pointerX.ToString("0") + ","
                              + pointerY.ToString("0") + " pt");
                }
            }
            finally
            {
                try { temp.Delete(); } catch (Exception ex) { Log.Error("deleting the guide's temp slide", ex); }
            }

            dynamic picture = slide.Shapes.AddPicture(
                path, Ppt.MsoFalse, Ppt.MsoTrue, 0, 0, slideWidth, slideHeight);
            picture.Name = GuideName;

            // AddPicture embeds it, so the file on disk has done its job.
            try { File.Delete(path); } catch { /* the temp folder can keep it */ }

            note = same
                 ? "This is the last slide, so there is no following chapter to aim at. The"
                   + " frame behind the shape is THIS slide's own first frame, which is not"
                   + " what will be on screen when its video stops."
                 : strippedToVideo
                   ? "The frame behind the shape is the opening frame of slide "
                     + (int)source.SlideIndex + "'s chapter -- the one that will be frozen"
                     + " on screen when this slide's video stops."
                   : "Slide " + (int)source.SlideIndex + " has no video on it, so the frame"
                     + " behind the shape is that whole slide rather than a video frame.";
            return picture;
        }

        /// <summary>
        /// The video's own rectangle, as fractions of the slide, so the pointer search can
        /// be confined to it.
        ///
        /// A UNION, because a slide can carry more than one video and the spotlight is
        /// aimed at the frame as a whole. With no video at all the answer is the whole
        /// slide, which is right: the guide is then a picture of a plain slide, and there
        /// is nothing better to narrow to.
        /// </summary>
        private static RectangleF VideoArea(List<dynamic> videos, double slideWidth, double slideHeight)
        {
            if (videos.Count == 0 || slideWidth <= 0 || slideHeight <= 0) return RectangleF.Empty;
            double left = double.MaxValue, top = double.MaxValue;
            double right = double.MinValue, bottom = double.MinValue;
            foreach (var video in videos)
            {
                try
                {
                    double l = Convert.ToDouble(video.Left), t = Convert.ToDouble(video.Top);
                    double w = Convert.ToDouble(video.Width), h = Convert.ToDouble(video.Height);
                    if (l < left) left = l;
                    if (t < top) top = t;
                    if (l + w > right) right = l + w;
                    if (t + h > bottom) bottom = t + h;
                }
                catch (Exception ex) { Log.Error("reading a video's bounds", ex); }
            }
            if (right <= left || bottom <= top) return RectangleF.Empty;
            return RectangleF.FromLTRB(
                (float)Math.Max(0, left / slideWidth), (float)Math.Max(0, top / slideHeight),
                (float)Math.Min(1, right / slideWidth), (float)Math.Min(1, bottom / slideHeight));
        }

        /// <summary>
        /// The shape to drag: a rounded rectangle, orange at 25%, with the instruction
        /// written inside it.
        ///
        /// ORANGE AND NOT BLACK, at the owner's request: "You can make the rounded
        /// rectangle orange (50% transparency) with text in it telling the end user to
        /// position it over the area of focus." Black at 50% is what the FINISHED
        /// spotlight is, so a black shape here would look like the answer while still being
        /// the question -- and the one being dragged is the HOLE, the exact inverse of what
        /// ends up shaded. A colour that cannot be mistaken for the result is the point.
        /// </summary>
        private static dynamic AddAim(dynamic slide, double slideWidth, double slideHeight,
                                      double centreX, double centreY)
        {
            double side = Math.Min(AimSidePoints, Math.Min(slideWidth, slideHeight) * 0.9);
            double left = centreX - side / 2;
            double top = centreY - side / 2;
            // ON THE SLIDE, WHOLLY. The pointer can be in a corner of the frame, and a
            // shape hanging half off the slide cannot be grabbed by its own handles.
            left = Math.Max(0, Math.Min(slideWidth - side, left));
            top = Math.Max(0, Math.Min(slideHeight - side, top));

            dynamic aim = slide.Shapes.AddShape(MsoShapeRoundedRectangle, left, top, side, side);
            aim.Name = AimName;

            dynamic fill = aim.Fill;
            fill.Visible = Ppt.MsoTrue;
            fill.Solid();
            fill.ForeColor.RGB = Bgr(0xFF, 0x6B, 0x00);
            fill.Transparency = AimTransparency;

            // NO OUTLINE, at the owner's request -- and it has to be said explicitly rather
            // than left alone, because a new AutoShape inherits the theme's line from its
            // p:style lnRef. Exactly the trap the finished spotlight documents below.
            aim.Line.Visible = Ppt.MsoFalse;

            try
            {
                dynamic frame = aim.TextFrame;
                // AUTOSIZE OFF FIRST. A shape that grows to fit its text would resize
                // itself as he typed or as the font fell back, and he is about to size it
                // by hand -- a shape that argues back while being dragged is worse than no
                // instruction at all.
                frame.AutoSize = PpAutoSizeNone;
                frame.WordWrap = Ppt.MsoTrue;
                dynamic text = frame.TextRange;
                text.Text = AimWords;
                text.Font.Size = 14;
                text.Font.Bold = Ppt.MsoTrue;
                text.Font.Color.RGB = Bgr(0xFF, 0xFF, 0xFF);
                text.ParagraphFormat.Alignment = PpAlignCenter;
            }
            catch (Exception ex) { Log.Error("writing the spotlight instruction", ex); }

            return aim;
        }

        // ------------------------------------------------------------------- produce

        /// <summary>
        /// Cuts the aimed shape out of a full-slide rectangle and makes the result the
        /// spotlight: black at 50%, no outline, front of the z-order, fading in after the
        /// video.
        /// </summary>
        internal static string Produce(dynamic app)
        {
            dynamic slide = Ppt.ActiveSlide(app);
            dynamic presentation = slide.Parent;

            if (Ppt.FindShapeByName(slide, SpotlightName) != null)
                throw new CommandException(
                    "This slide already has a shape called Spotlight.\n\n"
                    + "Delete it first. Producing a second one would stack two sheets of"
                    + " 50% black on each other, which reads as 75% and looks like a"
                    + " rendering fault rather than two shapes.");

            dynamic aim = FindAim(app, slide);
            double slideWidth = Convert.ToDouble(presentation.PageSetup.SlideWidth);
            double slideHeight = Convert.ToDouble(presentation.PageSetup.SlideHeight);

            try { app.StartNewUndoEntry(); } catch { /* not fatal */ }

            dynamic guide = Ppt.FindShapeByName(slide, GuideName);
            if (guide != null) try { guide.Delete(); } catch (Exception ex) { Log.Error("removing the guide", ex); }

            // THE INSTRUCTION MUST NOT SURVIVE THE SUBTRACT. Merge keeps the text of the
            // shape that is subtracted FROM, not of the one taken away -- but that is a
            // detail of this PowerPoint build, and a spotlight with "Drag and size this"
            // written across a video is the kind of thing that only gets noticed
            // on the projector. Emptied rather than relied upon.
            try { aim.TextFrame.DeleteText(); } catch { /* a shape with no text frame */ }

            dynamic cover = slide.Shapes.AddShape(Ppt.MsoShapeRectangle, 0, 0, slideWidth, slideHeight);
            cover.Name = "Spotlight Sheet";
            cover.Fill.Visible = Ppt.MsoTrue;
            cover.Fill.Solid();
            cover.Fill.ForeColor.RGB = 0;
            cover.Line.Visible = Ppt.MsoFalse;

            Show(app, slide);

            // ORDER IS THE WHOLE OPERATION. Subtract takes everything selected AFTER the
            // first shape out of the first shape, so the sheet is selected on its own and
            // the aimed shape is added to the selection. The other way round cuts a
            // slide-sized rectangle out of his little shape and leaves nothing.
            cover.Select(Ppt.MsoTrue);
            aim.Select(Ppt.MsoFalse);

            // ExecuteMso, not ShapeRange.MergeShapes: that method cannot be called
            // late-bound at all from here -- "Could not convert argument 0" through
            // dynamic, DISP_E_TYPEMISMATCH through InvokeMember. Measured, and recorded in
            // ShapesSection, which does its five merges the same way.
            if (!Mso.Execute(app, Mso.ShapesSubtract))
            {
                try { cover.Delete(); } catch { }
                throw new CommandException(
                    "PowerPoint would not run Merge Shapes > Subtract just now.\n\n"
                    + "That usually means the selection changed between the two shapes"
                    + " being picked. Nothing was changed; press Produce Spotlight again.");
            }

            dynamic spot = TheOneSelectedShape(app);
            if (spot == null)
                throw new CommandException(
                    "The subtract ran but did not leave one shape behind, so this stopped"
                    + " rather than guess which one is the spotlight.\n\n"
                    + "Press Ctrl+Z to put the slide back.");

            spot.Name = SpotlightName;
            spot.Fill.Visible = Ppt.MsoTrue;
            spot.Fill.Solid();
            spot.Fill.ForeColor.RGB = 0;
            spot.Fill.Transparency = SpotlightTransparency;

            // Without this the shape keeps the theme outline from its p:style lnRef -- the
            // same trap EnsureGradientBar documents, and a hairline round a 50% black sheet
            // is visible on a projector even though it is invisible on a laptop.
            spot.Line.Visible = Ppt.MsoFalse;

            try { spot.ZOrder(MsoBringToFront); } catch (Exception ex) { Log.Error("bringing the spotlight to the front", ex); }

            string timing = Animate(slide, spot);

            Show(app, slide);
            try { spot.Select(Ppt.MsoTrue); } catch { }

            var report = new StringBuilder();
            report.AppendLine("Spotlight made on slide " + (int)slide.SlideIndex + ".");
            report.AppendLine();
            report.AppendLine("Black at 50%, no outline, front of the z-order, and named"
                              + " Spotlight.");
            report.AppendLine(timing);
            Log.Write("Spotlight: produced on slide " + (int)slide.SlideIndex + " - " + timing);
            return report.ToString();
        }

        /// <summary>
        /// The Fade, after whatever ran before it.
        ///
        /// AFTER PREVIOUS RATHER THAN A DELAY ON THE VIDEO. The owner: "It fades in after
        /// the video plays." A delay would have to be the chapter's length, which changes
        /// whenever the trim does, and would then be wrong and silent. After Previous is
        /// the same answer the gradient bar already uses on these slides.
        /// </summary>
        private static string Animate(dynamic slide, dynamic spot)
        {
            try
            {
                dynamic sequence = slide.TimeLine.MainSequence;
                int spotId = (int)spot.Id;

                dynamic effect = null;
                bool anythingBefore = false;
                foreach (var existing in Ppt.Effects(slide))
                {
                    if (Ppt.ShapeIdOf(existing) == spotId) { if (effect == null) effect = existing; }
                    else anythingBefore = true;
                }

                if (effect == null)
                    effect = sequence.AddEffect(spot, MsoAnimEffectFade,
                                                Ppt.MsoAnimateLevelNone,
                                                Ppt.MsoAnimTriggerAfterPrevious);

                bool moved = PutBeforeTheGradientBar(slide, effect);

                // THE TIMING IS SET AFTER THE MOVE, not before. An effect that changes
                // position in the sequence is being given a different "previous", and
                // writing the trigger first means writing it against the old neighbour.
                effect.Timing.TriggerType = Ppt.MsoAnimTriggerAfterPrevious;
                effect.Timing.TriggerDelayTime = 0;
                effect.Timing.Duration = FadeInSeconds;

                return anythingBefore
                     ? "It fades in over 0.5 s, After Previous -- so it follows the video."
                       + (moved ? " It was moved above the gradient bar." : "")
                     : "It fades in over 0.5 s, After Previous. NOTE: this slide has no"
                       + " other animation, so there is nothing for it to follow and it"
                       + " will run as the slide opens. Split the video first if that is"
                       + " not what you wanted.";
            }
            catch (Exception ex)
            {
                Log.Error("animating the spotlight", ex);
                return "The shape is right but the Fade could not be added: " + ex.Message
                       + " Add a Fade entrance, After Previous, 0.5 s.";
            }
        }

        /// <summary>
        /// Moves the Fade above the gradient bar's own effect.
        ///
        /// THE OWNER, 2026-12-04, with a screenshot of PowerPlay showing it third: "the
        /// animation is being placed after the Gradient Bottom, rather than before it."
        /// <c>AddEffect</c> appends, and the gradient bar is already there -- so a new
        /// effect always lands last, which is the wrong end of the sequence.
        ///
        /// IT IS NOT MERELY TIDINESS. Both effects are After Previous, so the order IS the
        /// timing: last means the spotlight waits for the bar to finish flying in before
        /// it starts, which is half a second of a partly dimmed slide. Above the bar, the
        /// spotlight arrives as the video stops and the bar comes in over it.
        ///
        /// The FIRST gradient effect is the anchor, because a bar can carry more than one
        /// (a fly-in now, something else later) and the spotlight belongs above all of
        /// them. With no gradient bar on the slide there is nothing to move above, and
        /// last is then exactly right.
        /// </summary>
        private static bool PutBeforeTheGradientBar(dynamic slide, dynamic effect)
        {
            try
            {
                dynamic bar = Ppt.FindShapeByName(slide, Ppt.GradientBarName);
                if (bar == null) return false;
                int barId = (int)bar.Id;

                int target = -1, at = 1;
                foreach (var existing in Ppt.Effects(slide))
                {
                    if (Ppt.ShapeIdOf(existing) == barId) { target = at; break; }
                    at++;
                }
                if (target < 1) return false;

                int here = (int)effect.Index;
                if (here <= target) return false;
                effect.MoveTo(target);
                Log.Write("Spotlight: moved the Fade from " + here + " to " + target
                          + ", above " + Ppt.GradientBarName);
                return true;
            }
            catch (Exception ex)
            {
                // The spotlight itself is right; only its place in the list is not.
                Log.Error("moving the spotlight above the gradient bar", ex);
                return false;
            }
        }

        // -------------------------------------------------------------------- helpers

        /// <summary>
        /// The shape to cut out: the one Position armed, or whatever single shape is
        /// selected instead.
        ///
        /// THE SELECTION IS A REAL SECOND PATH, not a courtesy. He said the spotlight shape
        /// is "usually always derived from a rounded rectangle" -- usually, which means a
        /// freeform traced round a dialog, or an oval, has to work without anything here
        /// knowing about it. What it refuses is AMBIGUITY: two selected shapes, or the
        /// guide picture picked by accident.
        /// </summary>
        private static dynamic FindAim(dynamic app, dynamic slide)
        {
            dynamic named = Ppt.FindShapeByName(slide, AimName);
            if (named != null) return named;

            dynamic chosen = TheOneSelectedShape(app);
            string name = null;
            if (chosen != null) try { name = (string)chosen.Name; } catch { }

            if (chosen != null && !string.Equals(name, GuideName, StringComparison.OrdinalIgnoreCase))
                return chosen;

            throw new CommandException(
                "There is no shape to cut the spotlight out of.\n\n"
                + "Press Position Spotlight first -- it puts the frame you are aiming at on"
                + " the slide and gives you an orange shape to drag over it.\n\n"
                + "Or select exactly one shape of your own and press this again.");
        }

        private static dynamic TheOneSelectedShape(dynamic app)
        {
            try
            {
                dynamic selection = app.ActiveWindow.Selection;
                if ((int)selection.Type != Ppt.PpSelectionShapes) return null;
                dynamic range = selection.ShapeRange;
                if ((int)range.Count != 1) return null;
                return range[1];
            }
            catch { return null; }
        }

        /// <summary>
        /// Puts the slide in front, because Shape.Select acts on the ACTIVE slide and this
        /// command can be reached with a different one showing -- from the slide sorter, or
        /// with several slides selected. Select then either picks nothing or throws, and
        /// either way the subtract would act on the wrong selection.
        /// </summary>
        private static void Show(dynamic app, dynamic slide)
        {
            try { app.ActiveWindow.View.GotoSlide((int)slide.SlideIndex); }
            catch (Exception ex) { Log.Write("could not go to the slide: " + ex.Message); }
        }

        /// <summary>
        /// POWERPOINT'S RGB IS BGR. `Shape.Fill.ForeColor.RGB` is &amp;HBBGGRR, so writing
        /// 0xFF6B00 for orange stores a blue and looks like the wrong color was
        /// chosen rather than the wrong byte order.
        /// </summary>
        private static int Bgr(int r, int g, int b) { return (r & 0xFF) | ((g & 0xFF) << 8) | ((b & 0xFF) << 16); }
    }
}
