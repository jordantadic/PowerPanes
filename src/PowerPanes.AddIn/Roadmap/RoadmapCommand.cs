using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using PowerPanes.AddIn.Panes;
using PowerPanes.AddIn.VideoSegments;

namespace PowerPanes.AddIn.Roadmap
{
    /// <summary>What the dialog collected, handed to the builder in one piece.</summary>
    internal class RoadmapRequest
    {
        internal List<Section> Sections = new List<Section>();

        /// <summary>
        /// Backdrop photographs, taken in order, one per section. May be empty, and may be
        /// shorter than the section list -- sections past the end simply get no picture,
        /// which is a slide somebody can drop an image onto later rather than an error.
        /// </summary>
        internal List<string> Images = new List<string>();
    }

    /// <summary>
    /// PowerPath: builds a roadmap deck -- a slide to carry the Section Zoom tiles, and
    /// four slides per section behind it.
    ///
    /// ## What this cannot do, and why the tiles are a separate step
    ///
    /// **A Section Zoom tile cannot be created from code.** Measured 2026-12-01: there is
    /// no `AddZoom`, `AddSectionZoom`, `AddSlideZoom`, `AddSummaryZoom` or `AddZoomObject`
    /// on `Shapes`, and a tile reports `Shape.Type = -2` -- the object model can see one
    /// and has no idea what it is. `Duplicate()` keeps it a zoom but pointing at the SAME
    /// section, because the target id lives in XML COM cannot reach.
    ///
    /// So PowerPath builds everything else and leaves the tiles to PowerPoint's own
    /// Insert &gt; Zoom &gt; Section Zoom, after which <see cref="TileCommand"/> sizes and
    /// grids what appears. The owner chose that over having PowerPath rewrite the saved
    /// .pptx itself: one click of his, Microsoft's code makes the fragile part, and nothing
    /// here can damage a file.
    ///
    /// ## The measurements come from the owner's own deck
    ///
    /// Everything below is read out of the example roadmap deck, whose
    /// slides are 1440 x 810 pt, and scaled by <see cref="Reference"/> so the same
    /// proportions land on a deck of any size. Nothing is invented and nothing is a
    /// round number chosen because it looked right.
    /// </summary>
    internal static class RoadmapCommand
    {
        /// <summary>The width of the deck every measurement here was taken from, in points (20 inches).</summary>
        private const double Reference = 1440.0;

        // --- read from the example deck, at the reference width ---
        private const double PanelOpacityTitle = 0.25;     // alpha 25000 on the title slide
        private const double PanelOpacityList = 0.50;      // alpha 50000 on opening and closing
        private const double TitleSizeBig = 166.0;         // sz="16600"
        private const double TitleSizeSmall = 115.0;       // sz="11500"
        private const double TitleInsetTop = 36.0;         // tIns 457200 EMU
        private const double TitleInsetBottomList = 396.0; // bIns 5029200 EMU, which lifts the
                                                           // title into the top half of the slide
        private const double ListTop = 162.0;              // y 2057400 EMU
        private const double ListHeight = 648.0;           // cy 8229601 EMU
        private const double ListInsetBottom = 28.8;       // bIns 365760 EMU
        private const double ListSize = 50.0;              // sz="5000"
        private const double ListLeftIndent = 54.2;        // marL 688492 EMU
        private const double ListHangingIndent = -45.0;    // indent -571500 EMU
        private const double ListLineSpacing = 1.5;        // lnSpc 150000

        private const int MsoTrue = -1;
        private const int MsoFalse = 0;
        private const int ShapeRectangle = 1;              // msoShapeRectangle
        private const int AnchorMiddle = 3;                // msoAnchorMiddle
        private const int AlignCenter = 2;                 // msoAlignCenter
        private const int PlaceholderShape = 14;           // msoPlaceholder

        /// <summary>
        /// ppPlaceholderMediaClip. IT IS 10, AND IT WAS WRITTEN HERE AS 16, which is
        /// ppPlaceholderDate -- so the "keep the media placeholder" branch kept the date
        /// and deleted the media one. Caught by asking PowerPoint to add a 16 and reading
        /// back the name it gave: "Date Placeholder 1".
        /// </summary>
        private const int MediaPlaceholder = 10;
        private const int DashRound = 3;                   // msoLineRoundDot
        private const int Black = 0;
        private const int White = 16777215;

        internal static string Run(dynamic app, RoadmapRequest request)
        {
            if (request == null || request.Sections.Count == 0)
                throw new CommandException("There are no sections to build.");

            dynamic presentation = app.ActivePresentation;
            dynamic slides = presentation.Slides;
            if ((int)slides.Count < 1)
                throw new CommandException("This presentation has no slides, so there is nowhere to build.");

            dynamic active = Ppt.ActiveSlide(app);
            dynamic bodyLayout = active.CustomLayout;

            double slideW = (double)(float)presentation.PageSetup.SlideWidth;
            double slideH = (double)(float)presentation.PageSetup.SlideHeight;

            dynamic videoLayout = VideoLayout(active, slideW, slideH) ?? bodyLayout;
            double k = slideW / Reference;

            // ONE UNDO ENTRY FOR THE WHOLE BUILD. Forty slides should be one Ctrl+Z, and
            // without this they join whatever entry PowerPoint already had open -- see
            // Panes/Edits.cs for what that cost last time.
            Edits.NewUndoEntry(app, "PowerPath");

            var temporary = new List<string>();
            int at = (int)active.SlideIndex;
            var sectionStarts = new List<int>();
            int roadmapIndex = at + 1;

            try
            {
                dynamic roadmap = slides.AddSlide(roadmapIndex, bodyLayout);
                StripPlaceholders(roadmap, false);
                Ppt.ApplyFadeTransition(roadmap);

                int index = roadmapIndex + 1;
                for (int i = 0; i < request.Sections.Count; i++)
                {
                    Section section = request.Sections[i];
                    int number = i + 1;
                    sectionStarts.Add(index);

                    string backdrop = PrepareBackdrop(request, i, slideW / slideH, temporary);

                    BuildPanelSlide(slides, index++, bodyLayout, section.Name, number, k,
                                    slideW, slideH, backdrop, PanelOpacityTitle,
                                    TitleSizeBig, 0.0, null, null);

                    BuildPanelSlide(slides, index++, bodyLayout, section.Name, number, k,
                                    slideW, slideH, backdrop, PanelOpacityList,
                                    TitleSizeSmall, TitleInsetBottomList,
                                    Outline.LinesOr(section.Opening, number, "opening"), "OPENING");

                    BuildVideoSlide(slides, index++, videoLayout, number, k, slideW, slideH);

                    BuildPanelSlide(slides, index++, bodyLayout, section.Name, number, k,
                                    slideW, slideH, backdrop, PanelOpacityList,
                                    TitleSizeSmall, TitleInsetBottomList,
                                    Outline.LinesOr(section.Closing, number, "closing"), "CLOSING");
                }

                // SECTIONS AFTER SLIDES, AND IN DECK ORDER. AddBeforeSlide shifts the
                // SECTION indices around it but never the slide ones, so the starts
                // recorded above stay correct however many sections have been added.
                dynamic properties = presentation.SectionProperties;
                properties.AddBeforeSlide(roadmapIndex, "Roadmap");
                for (int i = 0; i < sectionStarts.Count; i++)
                    properties.AddBeforeSlide(sectionStarts[i], request.Sections[i].Name);

                CloseTheLastSection(properties, slides, index);

                GoTo(app, roadmapIndex);
            }
            finally
            {
                // The pictures are embedded by AddPicture, so the temp files have done
                // their job. Failing to delete one is not worth failing a build over.
                foreach (string path in temporary)
                    try { File.Delete(path); } catch { }
            }

            return Report(request, sectionStarts.Count, roadmapIndex);
        }

        /// <summary>
        /// Puts a section boundary after the last slide we built, so the last section ENDS.
        ///
        /// Without it the final section swallows everything that happened to be below the
        /// insertion point -- the owner's slide 18 ran straight into slide 19, which has
        /// nothing to do with the roadmap. A section is a range, so the only way to end one
        /// is to start another.
        ///
        /// It does nothing when there is nothing below (the sections already end where the
        /// deck does) and nothing when a section already starts there, which is the case
        /// when a roadmap is built immediately before an existing section.
        /// </summary>
        private static void CloseTheLastSection(dynamic properties, dynamic slides, int after)
        {
            try
            {
                if (after > Convert.ToInt32(slides.Count)) return;      // nothing below ours

                for (int i = 1; i <= Convert.ToInt32(properties.Count); i++)
                    if (Convert.ToInt32(properties.FirstSlide(i)) == after) return;

                properties.AddBeforeSlide(after, RemainingSection);
                Log.Write("PowerPath: added a '" + RemainingSection + "' section at slide "
                          + after + " so the last roadmap section ends there");
            }
            catch (Exception ex) { Log.Error("closing the last section", ex); }
        }

        /// <summary>
        /// The report as a single log line.
        ///
        /// Written without escape sequences on purpose: the version this replaced
        /// asked for carriage return and line feed as escapes, and they arrived in
        /// the file as REAL line breaks inside a string literal, which the compiler
        /// reported as "newline in constant" -- twice, because the explanatory
        /// comment had the same escapes in it. Comparing against the space
        /// character says the same thing and nothing can mangle it.
        /// </summary>
        private static string OneLine(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            var one = new StringBuilder(text.Length);
            foreach (char c in text) one.Append(c < ' ' ? ' ' : c);
            return one.ToString().Trim();
        }

        private const string RemainingSection = "Remaining Slides";

        // ------------------------------------------------------------------ slides

        /// <summary>
        /// The title, opening and closing slides, which are the SAME slide with two
        /// numbers changed: how opaque the panel is, and whether the title sits in the
        /// middle or is lifted into the top half to make room for a list. That is how the
        /// owner's deck is built, and building it as one method rather than three is what
        /// keeps the three slides looking like one another.
        /// </summary>
        private static void BuildPanelSlide(dynamic slides, int index, dynamic layout,
                                            string title, int number, double k,
                                            double slideW, double slideH, string backdrop,
                                            double opacity, double titleSize,
                                            double titleInsetBottom,
                                            List<string> lines, string listKind)
        {
            dynamic slide = slides.AddSlide(index, layout);
            StripPlaceholders(slide, false);
            Ppt.ApplyFadeTransition(slide);

            if (backdrop != null)
            {
                dynamic picture = slide.Shapes.AddPicture(backdrop, MsoFalse, MsoTrue,
                                                          0f, 0f, (float)slideW, (float)slideH);
                picture.Name = "!!BACKDROP_" + Two(number);
            }

            dynamic panel = slide.Shapes.AddShape(ShapeRectangle, 0f, 0f,
                                                  (float)slideW, (float)slideH);
            panel.Name = "!!TITLE_" + Two(number);
            panel.Fill.ForeColor.RGB = Black;
            panel.Fill.Transparency = (float)(1.0 - opacity);
            panel.Line.Visible = MsoFalse;

            dynamic frame = panel.TextFrame2;
            frame.WordWrap = MsoTrue;
            frame.AutoSize = 0;                       // msoAutoSizeNone
            frame.VerticalAnchor = AnchorMiddle;
            frame.MarginLeft = 0f;
            frame.MarginRight = 0f;
            frame.MarginTop = (float)(TitleInsetTop * k);
            frame.MarginBottom = (float)(titleInsetBottom * k);

            dynamic text = frame.TextRange;
            text.Text = title;
            text.ParagraphFormat.Alignment = AlignCenter;
            text.Font.Size = (float)(titleSize * k);
            text.Font.Bold = MsoTrue;        // owner, 2026-12-01: bold wherever it shows
            // WHITE, NOT A THEME COLOR. The panel behind it is always black, so the text
            // is always white; inheriting Background 1 the way the owner's deck does would
            // make it invisible the moment somebody ran this in a dark template.
            text.Font.Fill.ForeColor.RGB = White;
            // AND NO TYPEFACE IS SET AT ALL. The example deck uses a corporate font --
            // naming it here would both break on any machine without it and put brand
            // material in a tool meant for the general public. Saying nothing means the
            // text inherits the deck's own theme font.

            if (lines == null) return;

            dynamic box = slide.Shapes.AddTextbox(1,                       // msoTextOrientationHorizontal
                                                  0f, (float)(ListTop * k),
                                                  (float)slideW, (float)(ListHeight * k));
            box.Name = "!!" + listKind + "_" + Two(number);
            dynamic listFrame = box.TextFrame2;
            listFrame.WordWrap = MsoTrue;
            listFrame.MarginLeft = 0f;
            listFrame.MarginRight = 0f;
            listFrame.MarginTop = 0f;
            listFrame.MarginBottom = (float)(ListInsetBottom * k);

            var body = new StringBuilder();
            for (int i = 0; i < lines.Count; i++)
            {
                if (i > 0) body.Append('\r');
                body.Append(lines[i]);
            }

            dynamic listText = listFrame.TextRange;
            listText.Text = body.ToString();
            listText.Font.Size = (float)(ListSize * k);
            listText.Font.Fill.ForeColor.RGB = White;

            dynamic paragraphs = listText.ParagraphFormat;
            paragraphs.Alignment = AlignCenter;
            paragraphs.LeftIndent = (float)(ListLeftIndent * k);
            paragraphs.FirstLineIndent = (float)(ListHangingIndent * k);
            paragraphs.LineRuleWithin = MsoTrue;
            paragraphs.SpaceWithin = (float)ListLineSpacing;

            dynamic bullet = paragraphs.Bullet;
            bullet.Visible = MsoTrue;
            bullet.Character = 8226;                  // a round bullet
            bullet.Font.Name = "Arial";               // a system font, not a brand one
            bullet.Font.Fill.ForeColor.RGB = White;

            // THE BOX IS SIZED LAST, AND IT HAS TO BE.
            //
            // AddTextbox makes a box that AUTO-SIZES to its text, and it has no text yet,
            // so it collapses to one empty line the instant it is created -- measured at
            // 29 points where 432 was asked for. Switching auto-size off before the text
            // goes in only freezes it at that wrong height, which is what happened first:
            // the list was a correct-looking slide with a box a seventh of its height, and
            // the only visible symptom was text spilling out of a shape nobody had sized
            // wrongly.
            //
            // So: text first, auto-size off, then say what the geometry is.
            listFrame.AutoSize = 0;                   // msoAutoSizeNone
            box.Left = 0f;
            box.Top = (float)(ListTop * k);
            box.Width = (float)slideW;
            box.Height = (float)(ListHeight * k);
            listFrame.VerticalAnchor = AnchorMiddle;
        }

        /// <summary>
        /// The video slide. If the layout we picked carries a media placeholder, that IS
        /// the slot and nothing is drawn; otherwise a dashed frame says where the video
        /// goes. Drawing one on top of a real placeholder would give somebody two things
        /// to aim at, one of which does nothing.
        /// </summary>
        private static void BuildVideoSlide(dynamic slides, int index, dynamic layout,
                                            int number, double k, double slideW, double slideH)
        {
            dynamic slide = slides.AddSlide(index, layout);
            bool hasMedia = StripPlaceholders(slide, true);
            Ppt.ApplyFadeTransition(slide);

            if (hasMedia)
            {
                // FULL SCREEN, so a video dragged onto the slide snaps to the whole slide
                // (owner, 2026-12-01). The placeholder may come from the deck's own
                // template at whatever size that template uses, so it is sized here rather
                // than trusted.
                Om.Write("sizing the media placeholder", delegate
                {
                    dynamic media = FindMediaPlaceholder(slide);
                    if (media == null) return;
                    media.Left = 0f;
                    media.Top = 0f;
                    media.Width = (float)slideW;
                    media.Height = (float)slideH;
                    media.Name = "!!VIDEO_" + Two(number);
                });
                return;
            }

            double inset = slideW * 0.1;
            dynamic frame = slide.Shapes.AddShape(ShapeRectangle,
                                                  (float)inset, (float)(slideH * 0.1),
                                                  (float)(slideW - 2 * inset),
                                                  (float)(slideH * 0.8));
            frame.Name = "!!VIDEO_" + Two(number);
            frame.Fill.Visible = MsoFalse;
            frame.Line.ForeColor.RGB = White;
            frame.Line.DashStyle = DashRound;
            frame.Line.Weight = (float)(2.0 * k < 1 ? 1 : 2.0 * k);

            dynamic text = frame.TextFrame2.TextRange;
            text.Text = "Video";
            text.ParagraphFormat.Alignment = AlignCenter;
            text.Font.Size = (float)(40.0 * k);
            text.Font.Fill.ForeColor.RGB = White;
            frame.TextFrame2.VerticalAnchor = AnchorMiddle;
        }

        // ------------------------------------------------------------------ helpers

        /// <summary>
        /// Empties the placeholders a layout brought with it, because PowerPath places its
        /// own shapes and an empty "Click to add title" on top of them is noise that
        /// prints. Returns whether a MEDIA placeholder was found and kept.
        /// </summary>
        private static bool StripPlaceholders(dynamic slide, bool keepMedia)
        {
            bool media = false;
            dynamic shapes = slide.Shapes;
            for (int i = (int)shapes.Count; i >= 1; i--)
            {
                dynamic shape = shapes[i];
                int type;
                if (!Om.TryInt(delegate { return shape.Type; }, out type)) continue;
                if (type != PlaceholderShape) continue;

                if (keepMedia)
                {
                    int kind;
                    if (Om.TryInt(delegate { return shape.PlaceholderFormat.Type; }, out kind)
                        && kind == MediaPlaceholder)
                    {
                        media = true;
                        continue;
                    }
                }
                Om.Write("removing a layout placeholder", delegate { shape.Delete(); });
            }
            return media;
        }

        /// <summary>
        /// A layout carrying a MEDIA placeholder, so a video dropped on the slide snaps to
        /// the whole slide instead of landing wherever it was let go.
        ///
        /// Found BY ITS PLACEHOLDER rather than by its name. The first version of this
        /// looked for a layout called something with "video" in it, which works on the
        /// owner's template and on nobody else's -- and, worse, would have matched a
        /// layout named for video that had no media placeholder at all.
        ///
        /// Three steps, in order: a layout that already has one (the deck's own template,
        /// which is the right look); then one PowerPath made earlier in this deck; then a
        /// new one. **Measured 2026-12-01**: `CustomLayouts.Add` followed by
        /// `AddPlaceholder(ppPlaceholderMediaClip, ...)` really does produce a layout whose
        /// slides carry a full-screen media placeholder. `AddPlaceholder` on the SLIDE
        /// cannot do it -- it only restores a placeholder the layout already defines, and
        /// answers "Slide already contains maximum placeholders of this type" otherwise.
        /// </summary>
        private static dynamic VideoLayout(dynamic slide, double slideW, double slideH)
        {
            try
            {
                // THE LAYOUTS HANG OFF THE DESIGN'S MASTER, NOT OFF A LAYOUT'S PARENT.
                // `CustomLayout.Parent` looked like the obvious way to reach the master
                // the slide actually uses, and it answers `Master.CustomLayouts : Invalid
                // request` -- logged, caught, and the whole feature silently fell back to
                // a dashed rectangle. Going through the SLIDE's Design is both correct and
                // right for a deck with more than one design, where the presentation's
                // first master would have been a guess.
                dynamic layouts = slide.Design.SlideMaster.CustomLayouts;

                for (int i = 1; i <= (int)layouts.Count; i++)
                    if (HasMediaPlaceholder(layouts[i])) return layouts[i];

                dynamic made = layouts.Add((int)layouts.Count + 1);
                made.Name = VideoLayoutName;

                // A new layout arrives with title, date, footer and slide-number
                // placeholders inherited from the master. None of them belongs on a slide
                // that is nothing but a video.
                dynamic shapes = made.Shapes;
                for (int i = (int)shapes.Count; i >= 1; i--)
                    Om.Write("pruning the video layout", delegate { shapes[i].Delete(); });

                dynamic media = made.Shapes.AddPlaceholder(MediaPlaceholder, 0f, 0f,
                                                           (float)slideW, (float)slideH);
                media.Name = "Video";
                return made;
            }
            catch (Exception ex)
            {
                // No media placeholder is a dashed frame and a slide that still works, so
                // this is never worth failing a build over.
                Log.Error("making a video layout", ex);
                return null;
            }
        }

        private const string VideoLayoutName = "PowerPath Video";

        private static bool HasMediaPlaceholder(dynamic layout)
        {
            try
            {
                dynamic shapes = layout.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    int kind;
                    if (Om.TryInt(delegate { return shapes[i].PlaceholderFormat.Type; }, out kind)
                        && kind == MediaPlaceholder)
                        return true;
                }
            }
            catch { }
            return false;
        }

        private static dynamic FindMediaPlaceholder(dynamic slide)
        {
            dynamic shapes = slide.Shapes;
            for (int i = 1; i <= (int)shapes.Count; i++)
            {
                int kind;
                if (Om.TryInt(delegate { return shapes[i].PlaceholderFormat.Type; }, out kind)
                    && kind == MediaPlaceholder)
                    return shapes[i];
            }
            return null;
        }

        private static string PrepareBackdrop(RoadmapRequest request, int i, double aspect,
                                              List<string> temporary)
        {
            if (request.Images == null || i >= request.Images.Count) return null;
            string source = request.Images[i];
            if (string.IsNullOrEmpty(source) || !File.Exists(source)) return null;
            try
            {
                string prepared = Backdrop.Prepare(source, aspect);
                temporary.Add(prepared);
                return prepared;
            }
            catch (Exception ex)
            {
                // A picture that will not open is a missing backdrop, not a failed build.
                Log.Error("preparing the backdrop " + Path.GetFileName(source), ex);
                return null;
            }
        }

        private static void GoTo(dynamic app, int index)
        {
            try { app.ActiveWindow.View.GotoSlide(index); }
            catch (Exception ex) { Log.Error("going to the roadmap slide", ex); }
        }

        private static string Two(int n)
        {
            return n < 10 ? "0" + n : n.ToString();
        }

        private static string Report(RoadmapRequest request, int sections, int roadmapIndex)
        {
            var report = new StringBuilder();
            report.AppendLine("Built " + sections + " section(s) and "
                              + Outline.SlideCount(sections) + " slides, starting at slide "
                              + roadmapIndex + ".");
            report.AppendLine();

            int withText = 0, withPictures = 0;
            foreach (Section s in request.Sections)
                if (s.Opening.Count > 0 || s.Closing.Count > 0) withText++;
            foreach (string path in request.Images)
                if (!string.IsNullOrEmpty(path) && File.Exists(path)) withPictures++;

            if (withText < sections)
                report.AppendLine((sections - withText) + " section(s) got placeholder text"
                                  + " like SECTION_01_opening_01, ready for Ctrl+H.");
            if (withPictures < sections)
                report.AppendLine((sections - withPictures) + " section(s) have no backdrop"
                                  + " picture yet.");
            // NOTHING IS RETURNED, SO NO DIALOG APPEARS (owner, 2026-12-02: "we can now
            // remove the prompt dialog that precedes it").
            //
            // Everything it used to say is said somewhere better. The counts were in the
            // dialog's running summary BEFORE he pressed Build, which is when they could
            // still change his mind. The next step is the lit button and the tooltip under
            // it. What is left is detail worth keeping and not worth a click, so it goes
            // to the log -- the add-in's own record, which is where the last four bugs
            // were diagnosed from.
            Log.Write("PowerPath build: " + OneLine(report.ToString()));
            return null;
        }
    }
}
