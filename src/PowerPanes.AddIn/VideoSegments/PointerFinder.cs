using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace PowerPanes.AddIn.VideoSegments
{
    /// <summary>Where a mouse pointer was found in a frame, in image pixels.</summary>
    internal sealed class PointerHit
    {
        /// <summary>The pointer's HOTSPOT -- the pixel it is actually pointing at.</summary>
        internal int X;
        internal int Y;

        /// <summary>Zero-mean normalised cross-correlation, 0 to 1. See the threshold.</summary>
        internal double Score;

        /// <summary>"arrow" or "hand", for the log.</summary>
        internal string Which = "";

        /// <summary>The template width that matched, in image pixels.</summary>
        internal int Size;

        /// <summary>How long the search took, for the log.</summary>
        internal long Milliseconds;

        /// <summary>The toolbar rule threw this one out. Only ever set on a diagnostic list.</summary>
        internal bool Rejected;

        public override string ToString()
        {
            return Which + " " + Size + "px at " + X + "," + Y
                   + " score " + Score.ToString("0.000") + " in " + Milliseconds + " ms";
        }
    }

    /// <summary>
    /// Finds the Windows mouse pointer in an exported video frame, so the spotlight shape
    /// can start where the presenter was pointing.
    ///
    /// ## WHY THIS IS WORTH DOING AT ALL
    ///
    /// The owner called it a "longshot request", and the reason it is not one is that he
    /// also said what the pointer will be: "all videos will be from a windows operating
    /// system using the default mouse pointers (arrow or finger)". That turns an open image
    /// recognition problem into a closed one -- there are exactly two shapes to look for,
    /// and WINDOWS WILL HAND THEM OVER. <see cref="LoadCursor"/> with IDC_ARROW and
    /// IDC_HAND returns the very cursors the recording machine drew, so the template is
    /// not a drawing of a pointer, it IS the pointer. Nothing here was hand-traced or
    /// guessed, which is the only reason a ~0.8 correlation threshold means anything.
    ///
    /// ## HOW THE TEMPLATE GETS ITS ALPHA, WHICH IS THE WHOLE TRICK
    ///
    /// A cursor is part transparent and the match has to ignore those pixels, but there is
    /// no API that hands over a cursor's alpha channel -- <see cref="GetIconInfo"/> gives a
    /// mask bitmap whose meaning differs between 1-bit and 32-bit cursors, and Windows 11's
    /// are 32-bit with real antialiasing. So it is DRAWN TWICE, once on white and once on
    /// black, and the alpha falls out by algebra: a pixel composited over white reads
    /// a*C + (1-a)*255 and over black reads a*C, so the difference is (1-a)*255 and the
    /// alpha is known exactly. That works for both cursor formats without asking which it
    /// is, and it is also how the scaled templates get their edges right -- DrawIconEx is
    /// asked for each size directly, so Windows does the resampling.
    ///
    /// ## TWO STAGES, BECAUSE ONE WOULD BE TOO SLOW TO PUT BEHIND A BUTTON
    ///
    /// A full correlation at every position and every size is about 37 million windows of
    /// ~500 pixels each. So each window is first shown a dozen PROBE pixels -- half taken
    /// from the pointer's white body, half from its black outline -- and rejected the
    /// moment one of them disagrees. Nearly every position dies on its first or second
    /// probe, and only the survivors are correlated properly. Measured on real 1920-wide
    /// frames: see <c>tools/check-pointer.ps1</c>, which prints the time.
    ///
    /// ## WHAT IT IS NOT
    ///
    /// It is a suggestion, and the shape it places is still dragged by hand. So the cost of
    /// a miss is that the shape starts in the middle of the slide, which is where it started
    /// before this existed, and the cost of a WRONG answer is that it starts in the wrong
    /// place and is dragged anyway. That asymmetry is why the threshold is set where a
    /// false positive is unlikely rather than where every pointer is caught.
    /// </summary>
    internal static class PointerFinder
    {
        /// <summary>
        /// The correlation a match must reach.
        ///
        /// MEASURED, NOT CHOSEN. check-pointer.ps1 plants real cursors on real frames at
        /// known positions, through the same bilinear resize and JPEG quantisation a video
        /// puts them through, and reports the score of every true hit and the best score on
        /// frames with no pointer planted at all. This sits between the two.
        /// </summary>
        internal const double MinScore = 0.80;

        /// <summary>
        /// The template widths tried, in image pixels.
        ///
        /// A cursor is 32px at 100% on the recording machine and 48px at 150%, and the
        /// video is then scaled into a slide and the slide exported -- so the size in the
        /// export is the product of three unknown ratios and has to be searched for. This
        /// range brackets a 32px cursor recorded anywhere from 1.75x down to 0.45x.
        ///
        /// EVERY STEP, NOT EVERY FOURTH ONE, AND THAT WAS MEASURED THE HARD WAY. The first
        /// cut used 8 sizes about 20% apart. Planted cursors landing ON one of those sizes
        /// were found at 0.997 with zero pixels of error; planted cursors landing BETWEEN
        /// two of them were not found at all -- not scored low, not mislocated, missed
        /// outright, 10 times out of 10. A correlation over a 30px high-contrast shape has
        /// almost no scale tolerance, so the grid has to be fine enough that the true size is
        /// always within a pixel or so of a template. At small sizes that means every
        /// integer; past 32 a step of two is within the same tolerance in proportion.
        ///
        /// It costs almost nothing. The whole search was 40 ms with 15 templates, so the
        /// budget was never the problem -- the assumption that 20% steps would interpolate
        /// was.
        /// </summary>
        /// <summary>
        /// ## IT STARTS AT 20, AND THAT WAS MEASURED TOO
        ///
        /// It started at 14. A 14px hand template holds about forty opaque pixels, and
        /// forty pixels correlate with almost anything: with the gate reading tolerantly
        /// (see Tolerate) the small hands produced a 0.74 on a frame with no pointer in it
        /// at all, which is HIGHER than the owner's real hand pointer scores on the frames
        /// that do have one. No threshold separates those two, because the junk is not a
        /// near miss -- it is a small template finding its own shape in texture.
        ///
        /// 20px is where that stops and it costs nothing real: a pointer under 20px in the
        /// export is about four millimetres on a slide, which is not something anyone is
        /// being asked to look at.
        /// </summary>
        private static readonly int[] Sizes =
        {
            20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32,
            34, 36, 38, 40, 42, 44, 47, 50, 53, 56
        };

        private const int IdcArrow = 32512;
        private const int IdcHand = 32649;
        private const int DiNormal = 0x0003;

        /// <summary>A probe on the pointer's white body must be at least this bright.</summary>
        private const int BodyFloor = 140;

        /// <summary>A probe on the pointer's black outline must be at least this dark.</summary>
        private const int EdgeCeiling = 110;

        /// <summary>And the two must be this far apart, so a flat gray region cannot pass.</summary>
        private const int ProbeSpread = 60;

        private const int ProbesEach = 6;

        /// <summary>How many pixels the rough correlation uses.</summary>
        private const int CoarsePixels = 48;

        /// <summary>
        /// How far below the caller's floor the rough correlation may land and still be
        /// worth the full one.
        ///
        /// THIS IS A SPEED DEVICE AND NOTHING ELSE, so the margin is deliberately generous.
        /// Forty-eight pixels sampled over the glyph estimate the correlation of its four
        /// hundred to well inside a tenth; a quarter is four times that, and it is what
        /// keeps a real pointer that the rough pass happens to under-read from being thrown
        /// away before the real pass ever sees it. Tightening it to buy milliseconds is how
        /// this file's last speed-up started rejecting every pointer the owner had.
        /// </summary>
        private const double CoarseSlack = 0.25;

        // ------------------------------------------------------------------ public

        /// <summary>
        /// The best pointer in the frame, or null if nothing reached <see cref="MinScore"/>.
        /// </summary>
        /// <param name="pngPath">A frame exported by PowerPoint.</param>
        /// <param name="area">
        /// Where to look, as fractions of the image (0 to 1), or <see cref="RectangleF.Empty"/>
        /// for all of it. SEARCHING ONLY THE VIDEO IS BOTH FASTER AND MORE CORRECT: the
        /// guide is an export of a whole slide, and a pointer-shaped thing in the slide's
        /// own artwork is not a pointer the presenter left on screen.
        /// </param>
        internal static PointerHit Find(string pngPath, RectangleF area)
        {
            try
            {
                int width, height;
                byte[] image = LoadGray(pngPath, out width, out height);
                if (image == null) return null;
                return Search(image, width, height, area);
            }
            catch (Exception ex)
            {
                // A MISS IS NOT A FAILURE. Position Spotlight works perfectly well with the
                // shape in the middle of the slide, so nothing here may escape and stop it.
                Log.Error("looking for the mouse pointer", ex);
                return null;
            }
        }

        /// <summary>The search itself, on gray bytes, so a harness can drive it directly.</summary>
        internal static PointerHit Search(byte[] image, int width, int height, RectangleF area)
        {
            return Search(image, width, height, area, MinScore);
        }

        /// <summary>
        /// The same search with the bar set wherever the caller wants it.
        ///
        /// THIS EXISTS FOR THE HARNESS, and for one measurement that cannot be made any
        /// other way: run it at a floor of zero over frames with no pointer in them, and
        /// the answer is how close the nearest pointer-shaped thing in real content gets.
        /// That number is what <see cref="MinScore"/> has to clear, and reading it off a
        /// real corpus is the difference between a threshold and a guess.
        /// </summary>
        internal static PointerHit Search(byte[] image, int width, int height,
                                          RectangleF area, double floor)
        {
            foreach (PointerHit hit in Candidates(image, width, height, area, floor))
                if (!hit.Rejected) return hit;
            return null;
        }

        /// <summary>
        /// Every distinct place that scored, best first, INCLUDING the ones the toolbar
        /// rule threw out (marked <see cref="PointerHit.Rejected"/>).
        ///
        /// THIS IS THE DIAGNOSTIC WINDOW, and it earned its place. "Nothing above 0.80" is
        /// the same sentence whether the frame has no pointer in it, or has one that the
        /// probe gate rejected before it was ever scored -- and those need opposite fixes.
        /// The second one is what actually happened on the owner's first real run.
        /// </summary>
        internal static List<PointerHit> Candidates(byte[] image, int width, int height,
                                                    RectangleF area, double floor)
        {
            var clock = Stopwatch.StartNew();

            int x0 = 0, y0 = 0, x1 = width, y1 = height;
            if (!area.IsEmpty)
            {
                x0 = Clamp((int)Math.Floor(area.Left * width), 0, width);
                y0 = Clamp((int)Math.Floor(area.Top * height), 0, height);
                x1 = Clamp((int)Math.Ceiling(area.Right * width), 0, width);
                y1 = Clamp((int)Math.Ceiling(area.Bottom * height), 0, height);
            }

            // THE PROBE GATE READS THESE, NOT THE IMAGE. See Tolerate.
            byte[] darkest, brightest;
            Tolerate(image, width, height, out darkest, out brightest);

            var keep = new List<Candidate>();
            foreach (Template template in Templates())
            {
                if (template.Width > x1 - x0 || template.Height > y1 - y0) continue;
                // THE FLAT OFFSETS DEPEND ON THE IMAGE WIDTH, so they cannot be baked into
                // a template that is built once and reused: a 1920-wide guide and a 1280
                // wide one need different ones. Rebinding is a few thousand adds.
                Window window = template.For(width);
                Collect(template, window, image, darkest, brightest,
                        width, x0, y0, x1, y1, floor, keep);
            }

            keep.Sort(delegate (Candidate a, Candidate b) { return b.Score.CompareTo(a.Score); });

            var found = new List<PointerHit>();
            int skipped = 0;
            foreach (Candidate c in keep)
            {
                bool toolbar = IsSelectTool(c, image, width, height);
                if (toolbar) skipped++;
                found.Add(new PointerHit
                {
                    X = c.X + c.T.HotspotX,
                    Y = c.Y + c.T.HotspotY,
                    Score = c.Score,
                    Which = c.T.Which,
                    Size = c.T.Width,
                    Rejected = toolbar,
                    Milliseconds = clock.ElapsedMilliseconds
                });
            }

            clock.Stop();
            foreach (PointerHit hit in found)
            {
                hit.Milliseconds = clock.ElapsedMilliseconds;
                if (hit.Rejected)
                    Log.Write("mouse pointer: ignoring " + hit
                              + " -- it has a dropdown chevron beside it, so it is a toolbar"
                              + " button rather than the pointer");
            }
            if (found.Count == 0 || found.TrueForAll(delegate (PointerHit h) { return h.Rejected; }))
                Log.Write("mouse pointer: nothing above " + floor.ToString("0.00")
                          + " in " + clock.ElapsedMilliseconds + " ms"
                          + (skipped > 0 ? " (" + skipped + " toolbar button(s) ignored)" : ""));
            return found;
        }

        // ------------------------------------------------------------------ matching

        /// <summary>A position that scored, before the toolbar rule has had a look at it.</summary>
        private sealed class Candidate
        {
            internal Template T;
            internal int X, Y;
            internal double Score;
        }

        /// <summary>How many distinct places are kept, so a rejected one has successors.</summary>
        private const int TopK = 8;

        private static void Collect(Template t, Window w0, byte[] image,
                                    byte[] darkest, byte[] brightest, int stride,
                                    int x0, int y0, int x1, int y1, double floor,
                                    List<Candidate> keep)
        {
            int lastX = x1 - t.Width;
            int lastY = y1 - t.Height;
            int n = t.Dx.Length;
            int[] offset = w0.Offset;
            int[] probeOffset = w0.ProbeOffset;
            bool[] probeIsBody = t.ProbeIsBody;
            double[] value = t.Value;
            int[] coarseOffset = w0.CoarseOffset;
            double[] coarseValue = t.CoarseValue;
            int cn = coarseOffset.Length;

            for (int y = y0; y <= lastY; y++)
            {
                int row = y * stride;
                for (int x = x0; x <= lastX; x++)
                {
                    // STAGE ONE: a dozen pixels, abandoned on the first disagreement. The
                    // probes alternate outline, body, outline, body so that whichever kind
                    // the background happens to resemble, the other kind kills it at once.
                    //
                    // EACH PROBE READS THE BEST PIXEL WITHIN ONE OF ITS SPOT, not the spot
                    // itself. See Tolerate for why that is the difference between finding
                    // the owner's pointers and finding none of them.
                    int body = 255, edge = 0;
                    bool alive = true;
                    for (int p = 0; p < probeOffset.Length; p++)
                    {
                        int at = row + x + probeOffset[p];
                        if (probeIsBody[p])
                        {
                            int v = brightest[at];
                            if (v < BodyFloor) { alive = false; break; }
                            if (v < body) body = v;
                        }
                        else
                        {
                            int v = darkest[at];
                            if (v > EdgeCeiling) { alive = false; break; }
                            if (v > edge) edge = v;
                        }
                    }
                    if (!alive || body - edge < ProbeSpread) continue;

                    // STAGE ONE AND A HALF: the same correlation over four dozen pixels
                    // spread across the glyph. The probe gate answers "could this be a
                    // pointer at all"; this answers "is it anywhere near the right shape",
                    // for an eighth of the cost of answering it properly. Everything that
                    // survives both is then measured for real.
                    int head = row + x;
                    if (cn > 0)
                    {
                        double cSum = 0, cSq = 0, cCross = 0;
                        for (int i = 0; i < cn; i++)
                        {
                            double v = image[head + coarseOffset[i]];
                            cSum += v;
                            cSq += v * v;
                            cCross += v * coarseValue[i];
                        }
                        double cVar = cSq - cSum * cSum / cn;
                        if (cVar <= 1e-6) continue;
                        double rough = (cCross - cSum * t.CoarseMean)
                                       / Math.Sqrt(cVar * t.CoarseVariance);
                        if (rough <= floor - CoarseSlack) continue;
                    }

                    // STAGE TWO: the real thing, over every opaque pixel of the template.
                    // Zero-mean normalised correlation, so it does not care how bright or
                    // contrasty the frame is -- which matters because the same cursor is
                    // drawn over a white dialog and over a dark 3D viewport.
                    double sum = 0, sumSq = 0, cross = 0;
                    int from = head;
                    for (int i = 0; i < n; i++)
                    {
                        double v = image[from + offset[i]];
                        sum += v;
                        sumSq += v * v;
                        cross += v * value[i];
                    }
                    double varImage = sumSq - sum * sum / n;
                    if (varImage <= 1e-6) continue;
                    double score = (cross - sum * t.Mean) / Math.Sqrt(varImage * t.Variance);
                    if (score <= floor) continue;
                    Offer(keep, new Candidate { T = t, X = x, Y = y, Score = score });
                }
            }
        }

        /// <summary>
        /// The darkest and the brightest pixel within one pixel of every position: a 3x3
        /// erosion and a 3x3 dilation of the frame, each separable into two passes.
        /// </summary>
        /// <remarks>
        /// ## THE GATE WAS REJECTING EVERY REAL POINTER THE OWNER HAD
        ///
        /// MEASURED on his own five frames, at hand-verified cursor positions. The arrow in
        /// frame 5 correlates at 0.910 -- comfortably over the bar -- and the matcher
        /// reported 0.761 somewhere nearby instead. The two hands correlate at 0.70 and
        /// 0.76 and were not reported at all. Stage two was never reached in any of the
        /// three cases: the probe gate threw the position away first, and it threw away
        /// every position within two pixels of it as well, all 25 of them, on all three
        /// frames.
        ///
        /// The reason is structural rather than a tuning miss. The probes are chosen by
        /// farthest-point sampling, which deliberately puts them on the EXTREMITIES of the
        /// outline -- and a cursor outline is ONE PIXEL WIDE. The outline probe nearest the
        /// tip was reading 249 to 254 where the template says 12: pure white, because it
        /// was sitting one pixel outside an outline that is one pixel thick. Nothing about
        /// the match was wrong. The gate was asking a question that only an exact-pixel
        /// reproduction of this machine's own cursor could answer.
        ///
        /// ## WHY A TOLERANT READ RATHER THAN A LOOSER THRESHOLD
        ///
        /// Loosening BodyFloor or EdgeCeiling would not have helped: the reading was 254
        /// against a ceiling of 110, so the only threshold that admits it admits every white
        /// pixel in the frame. The error is positional, so the tolerance has to be
        /// positional too -- "is there a dark pixel within one of this spot", not "is this
        /// spot nearly dark".
        ///
        /// It keeps the gate's power where the gate earns its keep. A blank dialog has no
        /// dark pixel within one of ANY of the six outline probes, and a dark 3D viewport
        /// has no bright one; those still die on the first probe. What it stops rejecting
        /// is a real pointer drawn a fraction of a pixel away from ours.
        ///
        /// ## COST
        ///
        /// Two passes each over the frame, once per search, against a probe loop that runs
        /// a dozen reads at every one of two million positions for every template. Doing it
        /// inline instead -- nine reads per probe -- would have multiplied the hot loop by
        /// nine to save four million operations here.
        /// </remarks>
        private static void Tolerate(byte[] image, int w, int h,
                                     out byte[] darkest, out byte[] brightest)
        {
            var loRow = new byte[image.Length];
            var hiRow = new byte[image.Length];
            for (int y = 0; y < h; y++)
            {
                int row = y * w;
                for (int x = 0; x < w; x++)
                {
                    int i = row + x;
                    byte lo = image[i], hi = image[i];
                    if (x > 0)
                    {
                        byte v = image[i - 1];
                        if (v < lo) lo = v;
                        if (v > hi) hi = v;
                    }
                    if (x < w - 1)
                    {
                        byte v = image[i + 1];
                        if (v < lo) lo = v;
                        if (v > hi) hi = v;
                    }
                    loRow[i] = lo;
                    hiRow[i] = hi;
                }
            }

            darkest = new byte[image.Length];
            brightest = new byte[image.Length];
            for (int y = 0; y < h; y++)
            {
                int row = y * w;
                int up = y > 0 ? row - w : row;
                int down = y < h - 1 ? row + w : row;
                for (int x = 0; x < w; x++)
                {
                    int i = row + x;
                    byte lo = loRow[i], hi = hiRow[i];
                    byte v = loRow[up + x];
                    if (v < lo) lo = v;
                    v = loRow[down + x];
                    if (v < lo) lo = v;
                    v = hiRow[up + x];
                    if (v > hi) hi = v;
                    v = hiRow[down + x];
                    if (v > hi) hi = v;
                    darkest[i] = lo;
                    brightest[i] = hi;
                }
            }
        }

        /// <summary>
        /// Keeps the best few DISTINCT places, rather than the best few scores.
        ///
        /// Without the suppression a strong match would fill the whole list with its own
        /// neighbours -- every position within a pixel or two of it scores nearly as well,
        /// and every template size matches it too. The list exists so that a candidate the
        /// toolbar rule throws out has a genuine successor somewhere else in the frame.
        /// </summary>
        private static void Offer(List<Candidate> keep, Candidate c)
        {
            int cx = c.X + c.T.HotspotX, cy = c.Y + c.T.HotspotY;
            for (int i = 0; i < keep.Count; i++)
            {
                Candidate k = keep[i];
                int sep = Math.Max(4, (int)(0.6 * Math.Min(k.T.Width, c.T.Width)));
                if (Math.Abs(k.X + k.T.HotspotX - cx) < sep && Math.Abs(k.Y + k.T.HotspotY - cy) < sep)
                {
                    if (c.Score > k.Score) keep[i] = c;
                    return;
                }
            }
            keep.Add(c);
            if (keep.Count <= TopK) return;
            int worst = 0;
            for (int i = 1; i < keep.Count; i++) if (keep[i].Score < keep[worst].Score) worst = i;
            keep.RemoveAt(worst);
        }

        // ------------------------------------------------------- the owner's toolbar rule

        /// <summary>
        /// Is this match an application's own selection tool rather than the mouse pointer?
        ///
        /// ## THE OWNER'S RULE, AND IT IS A GOOD ONE
        ///
        /// The first measured false positive was not a false positive at all. The matcher
        /// found an arrow at 0.944 in the same place on all five of his frames, and the
        /// crop showed why: it is the SELECT TOOL in the recorded program's toolbar, whose icon
        /// genuinely IS a mouse pointer. No amount of threshold moves that -- it is the
        /// same shape.
        ///
        /// He supplied the discriminator: "There will always be that small down arrow to
        /// the right of it, so if you see that you can ignore it." A split button carries a
        /// dropdown chevron; a pointer lying on the screen does not.
        ///
        /// ## WHAT A CHEVRON LOOKS LIKE, MEASURED RATHER THAN IMAGINED
        ///
        /// Read off frame 1 as a darkness map, next to the 31px match at 793,10: a mark 5
        /// pixels wide and 3 tall, 5 then 3 then 1, about 27 pixels to the right of the
        /// arrow's tip and a little below it. The two upright button borders in the same
        /// band are 1 pixel wide and 30 tall, and the toolbar's own edges run the full
        /// width -- so "narrow, short, wider than it is tall, and narrowing downwards"
        /// separates the chevron from everything else there without a single tuned offset.
        ///
        /// ## WHY IT IS A SHAPE TEST AND NOT A TEMPLATE
        ///
        /// A chevron's size follows the application's UI scale, not the cursor's, and the
        /// two are only loosely related. Counting dark pixels per row and requiring them to
        /// narrow downwards holds at any size; a template would need its own size sweep to
        /// say the same thing more slowly.
        /// </summary>
        private static bool IsSelectTool(Candidate c, byte[] image, int width, int height)
        {
            try
            {
                int size = c.T.Width;
                // The band starts inside the template's own box, because an arrow glyph
                // fills only the left of it -- the measured chevron sat at 0.87 of the
                // template width, still inside the box and well clear of the arrow.
                int bx0 = c.X + (int)(size * 0.35);
                int bx1 = Math.Min(width - 1, c.X + (int)(size * 2.2));
                int by0 = c.Y;
                int by1 = Math.Min(height - 1, c.Y + (int)(size * 1.2));
                if (bx1 - bx0 < 4 || by1 - by0 < 3) return false;

                // THE TEMPLATE'S OWN PIXELS ARE TAKEN OUT FIRST, dilated by one. Otherwise
                // the arrow itself is the biggest mark in the band and every shape test
                // below is really being asked about the arrow.
                int bw = bx1 - bx0 + 1, bh = by1 - by0 + 1;
                var covered = new bool[bw * bh];
                for (int i = 0; i < c.T.Dx.Length; i++)
                    for (int oy = -1; oy <= 1; oy++)
                        for (int ox = -1; ox <= 1; ox++)
                        {
                            int px = c.X + c.T.Dx[i] + ox - bx0;
                            int py = c.Y + c.T.Dy[i] + oy - by0;
                            if (px >= 0 && px < bw && py >= 0 && py < bh) covered[py * bw + px] = true;
                        }

                // Ink is whatever stands out from the band's own background, in EITHER
                // direction -- a dark chevron on a light toolbar and a light one on a dark
                // toolbar are the same rule, and programs ship both themes.
                var band = new byte[bw * bh];
                for (int y = 0; y < bh; y++)
                    for (int x = 0; x < bw; x++)
                        band[y * bw + x] = image[(by0 + y) * width + bx0 + x];
                int backdrop = Median(band);

                var ink = new bool[bw * bh];
                for (int i = 0; i < ink.Length; i++)
                    ink[i] = !covered[i] && Math.Abs(band[i] - backdrop) > InkFromBackdrop;

                return HasChevron(ink, bw, bh, size);
            }
            catch (Exception ex)
            {
                // A test that cannot run must not reject a real pointer.
                Log.Error("checking for a toolbar dropdown", ex);
                return false;
            }
        }

        /// <summary>
        /// How far from the band's own background a pixel counts as a mark.
        ///
        /// 30, NOT 50, AND THE DIFFERENCE IS A WHOLE CLASS OF FALSE POSITIVE. A chevron is
        /// five pixels wide at full size, so any resampling on the way into the export
        /// blurs it almost entirely: printed as a darkness map at 0.93 scale its top row
        /// reads two separated pixels at a threshold of 50 and a solid five at 30, and at
        /// 0.78 its bottom row vanishes completely at 50. The shape test below then says
        /// "no chevron", the toolbar's select tool stops being recognised as a toolbar
        /// button, and it wins the frame at 0.95 -- which it did, on every planted cursor
        /// at those two scales.
        ///
        /// The mark it has to separate from is a button border, which is 1 pixel wide and
        /// the full height of the band, and those are thrown out on shape rather than on
        /// contrast. So the contrast test is only here to find the marks at all, and
        /// reading it faintly costs nothing.
        /// </summary>
        private const int InkFromBackdrop = 30;

        /// <summary>
        /// Any connected mark in the band that is small, wider than tall, and narrows to a
        /// point BELOW ITS WIDEST ROW.
        ///
        /// ## IT USED TO SAY "FROM ITS TOP ROW", AND COMPRESSION BROKE THAT
        ///
        /// A chevron is five pixels wide and three tall. Printed as a darkness map off a
        /// frame that had been rescaled to 0.93 and saved at JPEG quality 72 -- which is
        /// what a video does to one -- its rows read 4, 6, 4, 2: the blur spreads the
        /// widest row DOWNWARDS and clips the top one. Requiring the top row to be the
        /// widest therefore reported no chevron, the toolbar's select tool stopped being
        /// recognised as a toolbar button, and it won every frame at 0.95.
        ///
        /// Nothing about the shape had changed. "Narrows downwards" is the real property
        /// and it still held perfectly; the old test was a stricter sentence that happened
        /// to be true of a crisp chevron. Measuring from the widest row says the same thing
        /// about a chevron and still says nothing about a blob, whose bottom row is as wide
        /// as its middle, or about a button border, which is one pixel wide.
        /// </summary>
        private static bool HasChevron(bool[] ink, int bw, int bh, int size)
        {
            // HOW BIG A CHEVRON ACTUALLY IS, MEASURED rather than allowed for generously.
            // Beside a 31px arrow it is 5 wide and 3 tall; beside the same arrow rescaled
            // to 28 it blurs to 6 and 4. That is 0.16 to 0.21 of the arrow across and 0.10
            // to 0.14 down. The ceilings were 0.55 and 0.45 -- three times the mark they
            // describe -- which let a 26x21 blob beside a 48px hand pass the shape test and
            // throw away a real planted cursor. These still leave half as much room again
            // as the widest chevron ever measured.
            int widest = Math.Max(3, (int)(size * 0.35));
            int tallest = Math.Max(2, (int)(size * 0.30));
            var seen = new bool[ink.Length];
            var stack = new Stack<int>();
            var rowWidth = new int[bh];

            for (int start = 0; start < ink.Length; start++)
            {
                if (!ink[start] || seen[start]) continue;
                seen[start] = true;
                stack.Push(start);
                int minX = bw, maxX = -1, minY = bh, maxY = -1, count = 0;
                for (int i = 0; i < bh; i++) rowWidth[i] = 0;

                while (stack.Count > 0)
                {
                    int at = stack.Pop();
                    int x = at % bw, y = at / bw;
                    count++;
                    rowWidth[y]++;
                    if (x < minX) minX = x;
                    if (x > maxX) maxX = x;
                    if (y < minY) minY = y;
                    if (y > maxY) maxY = y;
                    // Eight-connected: a chevron drawn one pixel per step is a diagonal
                    // chain, and four-connectivity would read it as several marks.
                    for (int oy = -1; oy <= 1; oy++)
                        for (int ox = -1; ox <= 1; ox++)
                        {
                            int nx = x + ox, ny = y + oy;
                            if (nx < 0 || ny < 0 || nx >= bw || ny >= bh) continue;
                            int to = ny * bw + nx;
                            if (ink[to] && !seen[to]) { seen[to] = true; stack.Push(to); }
                        }
                }

                int w = maxX - minX + 1, h = maxY - minY + 1;
                if (w < 3 || w > widest) continue;      // a button border is 1 wide, a rule is the band
                if (h < 2 || h > tallest) continue;
                if (h > w) continue;                    // a chevron is wider than it is tall
                if (count < 5 || count > w * h) continue;

                // Narrowing downwards, which is what makes it a chevron and not a blob.
                // Measured from the WIDEST row rather than the top one -- see above.
                int peakAt = minY;
                for (int y = minY; y <= maxY; y++) if (rowWidth[y] > rowWidth[peakAt]) peakAt = y;
                int peak = rowWidth[peakAt], bottom = rowWidth[maxY];
                if (peak < 3) continue;                 // too faint to be a mark of its own
                if (peakAt - minY > h / 2) continue;    // the point has to be below the body
                if (bottom * 2 > peak) continue;        // and it has to BE a point
                bool narrows = true;
                for (int y = peakAt; y < maxY; y++) if (rowWidth[y + 1] > rowWidth[y]) { narrows = false; break; }
                if (narrows) return true;
            }
            return false;
        }

        private static int Median(byte[] values)
        {
            var counts = new int[256];
            foreach (byte v in values) counts[v]++;
            int half = values.Length / 2, running = 0;
            for (int v = 0; v < 256; v++)
            {
                running += counts[v];
                if (running > half) return v;
            }
            return 128;
        }

        // ----------------------------------------------------------------- templates

        /// <summary>The template's pixel offsets flattened for one image width.</summary>
        private sealed class Window
        {
            internal int Stride;
            internal int[] Offset;
            internal int[] ProbeOffset;
            internal int[] CoarseOffset;
        }

        /// <summary>One cursor at one size, reduced to what the match needs.</summary>
        private sealed class Template
        {
            internal string Which;
            internal int Width, Height, HotspotX, HotspotY;

            /// <summary>Solid pixels of the cursor: where they are, and how bright.</summary>
            internal int[] Dx;
            internal int[] Dy;
            internal double[] Value;

            internal double Mean, Variance;

            /// <summary>Indices into <see cref="Dx"/> of the dozen cheap-rejection pixels.</summary>
            internal int[] ProbeIndex;
            internal bool[] ProbeIsBody;

            /// <summary>
            /// A few dozen pixels spread over the whole glyph, for the rough correlation
            /// that stands between the probe gate and the real one. See CoarseFloor.
            /// </summary>
            internal int[] CoarseIndex;
            internal double[] CoarseValue;
            internal double CoarseMean, CoarseVariance;

            private Window _bound;

            internal Window For(int stride)
            {
                if (_bound != null && _bound.Stride == stride) return _bound;
                var flat = new int[Dx.Length];
                for (int i = 0; i < flat.Length; i++) flat[i] = Dy[i] * stride + Dx[i];
                var probes = new int[ProbeIndex.Length];
                for (int p = 0; p < probes.Length; p++) probes[p] = flat[ProbeIndex[p]];
                var coarse = new int[CoarseIndex.Length];
                for (int p = 0; p < coarse.Length; p++) coarse[p] = flat[CoarseIndex[p]];
                _bound = new Window
                {
                    Stride = stride,
                    Offset = flat,
                    ProbeOffset = probes,
                    CoarseOffset = coarse
                };
                return _bound;
            }
        }

        private static List<Template> _cache;

        /// <summary>
        /// Both cursors at every size, built once. The cursors themselves never change
        /// while PowerPoint is running, and rebuilding them per press would mean 32 icon
        /// draws and two GDI handles every time.
        /// </summary>
        private static List<Template> Templates()
        {
            if (_cache != null) return _cache;
            var built = new List<Template>();
            foreach (var pair in new[] { new object[] { "arrow", IdcArrow },
                                         new object[] { "hand", IdcHand } })
            {
                string which = (string)pair[0];
                int id = (int)pair[1];
                IntPtr cursor = LoadCursor(IntPtr.Zero, id);
                if (cursor == IntPtr.Zero) { Log.Write("no " + which + " cursor to match against"); continue; }

                int naturalW, naturalH, hotX, hotY;
                if (!Measure(cursor, out naturalW, out naturalH, out hotX, out hotY)) continue;

                foreach (int size in Sizes)
                {
                    int h = (int)Math.Round((double)size * naturalH / Math.Max(1, naturalW));
                    double shareX = (double)hotX / Math.Max(1, naturalW);
                    double shareY = (double)hotY / Math.Max(1, naturalH);

                    // TWO OF EACH, CRISP AND SOFTENED, and the second one is not a
                    // refinement -- it is half the hit rate. A cursor that reaches a slide
                    // export unscaled is sharp, and Windows' own render matches it at
                    // 0.998. A cursor that was resampled on the way -- a 4K recording
                    // squeezed into a 1920 export, a video inset on a slide -- arrives
                    // SOFT, and a sharp template scores it 0.55 and loses it entirely.
                    // Softening is done the only way that is faithful: render large and
                    // resample down, which is what happened to the real one.
                    Template crisp = Build(which, cursor, size, h, shareX, shareY, false);
                    if (crisp != null) built.Add(crisp);
                    Template soft = Build(which, cursor, size, h, shareX, shareY, true);
                    if (soft != null) built.Add(soft);
                }
            }
            _cache = built;
            Log.Write("mouse pointer: " + built.Count + " templates ready");
            return _cache;
        }

        private static Template Build(string which, IntPtr cursor, int w, int h,
                                      double hotShareX, double hotShareY, bool soften)
        {
            // BOTH COMPOSITES ARE RESAMPLED, NOT THE FINISHED TEMPLATE, and that ordering
            // is what keeps the alpha algebra below correct. Compositing and resampling are
            // both linear, so (cursor over white) shrunk and (cursor over black) shrunk
            // still differ by exactly (1-a)*255 at every pixel -- the partial coverage the
            // resample creates simply shows up as partial alpha, which is the truth.
            byte[] overWhite = Render(cursor, w, h, Color.White, soften);
            byte[] overBlack = Render(cursor, w, h, Color.Black, soften);
            if (overWhite == null || overBlack == null) return null;

            var dx = new List<int>();
            var dy = new List<int>();
            var value = new List<double>();

            for (int y = 0; y < h; y++)
                for (int x = 0; x < w; x++)
                {
                    int i = y * w + x;
                    // alpha = 1 - (white - black)/255, so a pixel the cursor covers fully
                    // reads the same over both backgrounds and a transparent one differs by
                    // the full 255. Only the solid core is matched -- the antialiased rim
                    // takes its colour from whatever is behind it, which is unknown here.
                    if (overWhite[i] - overBlack[i] > 26) continue;     // under ~90% opaque
                    dx.Add(x);
                    dy.Add(y);
                    value.Add(overBlack[i]);
                }

            if (dx.Count < 40) return null;                 // too small to say anything

            var t = new Template
            {
                Which = soften ? which + "~" : which,
                Width = w,
                Height = h,
                HotspotX = (int)Math.Round(hotShareX * w),
                HotspotY = (int)Math.Round(hotShareY * h),
                Dx = dx.ToArray(),
                Dy = dy.ToArray(),
                Value = value.ToArray()
            };

            double sum = 0, sumSq = 0;
            foreach (double v in t.Value) { sum += v; sumSq += v * v; }
            t.Mean = sum / t.Value.Length;
            t.Variance = sumSq - sum * sum / t.Value.Length;
            if (t.Variance <= 1e-6) return null;            // flat, nothing to correlate

            if (!Probes(t)) return null;
            Coarsen(t);
            return t;
        }

        /// <summary>
        /// Picks the pixels the rough correlation reads: spread over the whole glyph by the
        /// same farthest-point walk the probes use, so they sample the shape rather than
        /// the first few raster rows of it.
        /// </summary>
        private static void Coarsen(Template t)
        {
            var all = new List<int>();
            for (int i = 0; i < t.Value.Length; i++) all.Add(i);

            int want = Math.Min(CoarsePixels, all.Count);
            int[] picks = want >= all.Count ? all.ToArray() : Spread(t, all, want);

            t.CoarseIndex = picks;
            t.CoarseValue = new double[picks.Length];
            double sum = 0, sumSq = 0;
            for (int i = 0; i < picks.Length; i++)
            {
                double v = t.Value[picks[i]];
                t.CoarseValue[i] = v;
                sum += v;
                sumSq += v * v;
            }
            t.CoarseMean = sum / picks.Length;
            t.CoarseVariance = sumSq - sum * sum / picks.Length;
            // A flat sample cannot correlate, so let everything through to the real pass.
            if (t.CoarseVariance <= 1e-6)
            {
                t.CoarseIndex = new int[0];
                t.CoarseValue = new double[0];
            }
        }

        /// <summary>
        /// Picks the probe pixels: a dozen taken from the pointer's white body and its
        /// black outline, as far apart from each other as they can be.
        ///
        /// SPREAD IS NOT A NICETY, IT IS THE WHOLE GATE. The first cut took probes at even
        /// intervals through the pixel list, which is in raster order -- and on a small
        /// softened template with only three dark pixels left, that handed back the SAME
        /// pixel six times. The gate then read "one dark pixel and one bright pixel sixty
        /// levels apart", which is any edge in any picture, and the matcher spent its time
        /// correlating against panel borders. Farthest-point selection instead, so the six
        /// walk around the outline, and a template that cannot supply enough distinct
        /// pixels of either kind is dropped rather than searched with a gate that cannot
        /// reject anything.
        /// </summary>
        private static bool Probes(Template t)
        {
            var body = new List<int>();
            var edge = new List<int>();
            for (int i = 0; i < t.Value.Length; i++)
            {
                if (t.Value[i] >= 200) body.Add(i);
                else if (t.Value[i] <= 70) edge.Add(i);
            }

            if (body.Count < ProbesEach * 2 || edge.Count < ProbesEach * 2) return false;

            int[] bodyPicks = Spread(t, body, ProbesEach);
            int[] edgePicks = Spread(t, edge, ProbesEach);

            var index = new List<int>();
            var isBody = new List<bool>();
            for (int k = 0; k < ProbesEach; k++)
            {
                // Outline first in each pair: most of a frame is not dark, so an outline
                // probe is the cheaper rejection.
                index.Add(edgePicks[k]); isBody.Add(false);
                index.Add(bodyPicks[k]); isBody.Add(true);
            }
            t.ProbeIndex = index.ToArray();
            t.ProbeIsBody = isBody.ToArray();
            return true;
        }

        /// <summary>
        /// Farthest-point sampling: start at one pixel, then repeatedly take whichever
        /// candidate is furthest from everything taken so far.
        /// </summary>
        private static int[] Spread(Template t, List<int> from, int want)
        {
            var taken = new List<int> { from[0] };
            var far = new double[from.Count];
            for (int i = 0; i < far.Length; i++) far[i] = Distance(t, from[i], taken[0]);

            while (taken.Count < want)
            {
                int bestAt = 0;
                for (int i = 1; i < far.Length; i++) if (far[i] > far[bestAt]) bestAt = i;
                int chosen = from[bestAt];
                taken.Add(chosen);
                far[bestAt] = -1;
                for (int i = 0; i < far.Length; i++)
                {
                    if (far[i] < 0) continue;
                    double d = Distance(t, from[i], chosen);
                    if (d < far[i]) far[i] = d;
                }
            }
            return taken.ToArray();
        }

        private static double Distance(Template t, int a, int b)
        {
            double dx = t.Dx[a] - t.Dx[b], dy = t.Dy[a] - t.Dy[b];
            return dx * dx + dy * dy;
        }

        // -------------------------------------------------------------------- pixels

        /// <summary>The image as one gray byte per pixel. Rec.601 luma, which is what a
        /// video codec thinks brightness is.</summary>
        internal static byte[] LoadGray(string path, out int width, out int height)
        {
            width = height = 0;
            using (var file = new Bitmap(path))
            using (var bmp = new Bitmap(file.Width, file.Height, PixelFormat.Format32bppArgb))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    // ON WHITE, because a PNG exported from PowerPoint can be transparent
                    // where the slide is, and a transparent pixel read raw is black -- which
                    // would hand the matcher a huge dark region to find outlines in.
                    g.Clear(Color.White);
                    g.DrawImageUnscaled(file, 0, 0);
                }
                width = bmp.Width;
                height = bmp.Height;
                return Gray(bmp);
            }
        }

        private static byte[] Gray(Bitmap bmp)
        {
            var gray = new byte[bmp.Width * bmp.Height];
            BitmapData data = bmp.LockBits(new Rectangle(0, 0, bmp.Width, bmp.Height),
                                           ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                var row = new byte[data.Stride];
                for (int y = 0; y < bmp.Height; y++)
                {
                    Marshal.Copy(data.Scan0 + y * data.Stride, row, 0, data.Stride);
                    int at = y * bmp.Width;
                    for (int x = 0; x < bmp.Width; x++)
                    {
                        int i = x * 4;
                        gray[at + x] = (byte)((row[i + 2] * 77 + row[i + 1] * 151 + row[i] * 28) >> 8);
                    }
                }
            }
            finally { bmp.UnlockBits(data); }
            return gray;
        }

        /// <summary>How much larger the softened family is drawn before being shrunk.</summary>
        private const int SoftenFactor = 3;

        private static byte[] Render(IntPtr cursor, int w, int h, Color back, bool soften)
        {
            try
            {
                int dw = soften ? w * SoftenFactor : w;
                int dh = soften ? h * SoftenFactor : h;
                using (var drawn = new Bitmap(dw, dh, PixelFormat.Format32bppArgb))
                {
                    using (var g = Graphics.FromImage(drawn))
                    {
                        g.Clear(back);
                        IntPtr hdc = g.GetHdc();
                        try { DrawIconEx(hdc, 0, 0, cursor, dw, dh, 0, IntPtr.Zero, DiNormal); }
                        finally { g.ReleaseHdc(hdc); }
                    }
                    if (!soften) return Gray(drawn);

                    using (var small = new Bitmap(w, h, PixelFormat.Format32bppArgb))
                    {
                        using (var g = Graphics.FromImage(small))
                        {
                            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                            g.DrawImage(drawn, 0, 0, w, h);
                        }
                        return Gray(small);
                    }
                }
            }
            catch (Exception ex) { Log.Error("drawing a cursor to match against", ex); return null; }
        }

        private static bool Measure(IntPtr cursor, out int w, out int h, out int hotX, out int hotY)
        {
            w = h = 32; hotX = hotY = 0;
            ICONINFO info;
            if (!GetIconInfo(cursor, out info)) return false;
            try
            {
                hotX = info.xHotspot;
                hotY = info.yHotspot;
                var bitmap = new BITMAP();
                IntPtr which = info.hbmColor != IntPtr.Zero ? info.hbmColor : info.hbmMask;
                if (GetObject(which, Marshal.SizeOf(typeof(BITMAP)), ref bitmap) != 0
                    && bitmap.bmWidth > 0 && bitmap.bmHeight > 0)
                {
                    w = bitmap.bmWidth;
                    // A 1-BIT CURSOR'S MASK IS DOUBLE HEIGHT -- the AND mask stacked on the
                    // XOR mask. Reading that as the cursor's height would halve every
                    // template's aspect ratio and nothing would ever match.
                    h = info.hbmColor != IntPtr.Zero ? bitmap.bmHeight : bitmap.bmHeight / 2;
                }
                return w > 0 && h > 0;
            }
            finally
            {
                if (info.hbmMask != IntPtr.Zero) DeleteObject(info.hbmMask);
                if (info.hbmColor != IntPtr.Zero) DeleteObject(info.hbmColor);
            }
        }

        private static int Clamp(int v, int lo, int hi) { return v < lo ? lo : (v > hi ? hi : v); }

        // --------------------------------------------------------------------- native

        [StructLayout(LayoutKind.Sequential)]
        private struct ICONINFO
        {
            public bool fIcon;
            public int xHotspot;
            public int yHotspot;
            public IntPtr hbmMask;
            public IntPtr hbmColor;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAP
        {
            public int bmType, bmWidth, bmHeight, bmWidthBytes;
            public short bmPlanes, bmBitsPixel;
            public IntPtr bmBits;
        }

        /// <summary>Shared, so it is NOT destroyed -- DestroyCursor on a shared cursor is
        /// how an add-in breaks the mouse pointer for the whole session.</summary>
        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr LoadCursor(IntPtr hInstance, int lpCursorName);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool GetIconInfo(IntPtr hIcon, out ICONINFO info);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool DrawIconEx(IntPtr hdc, int x, int y, IntPtr icon,
                                              int cx, int cy, int step, IntPtr brush, int flags);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr handle);

        [DllImport("gdi32.dll")]
        private static extern int GetObject(IntPtr handle, int size, ref BITMAP into);
    }
}
