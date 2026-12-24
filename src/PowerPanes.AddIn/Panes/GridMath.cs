using System;
using System.Collections.Generic;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Where a set of shapes goes when it is laid out as a grid.
    ///
    /// DELIBERATELY FREE OF POWERPOINT, like <see cref="SegmentMath"/> and
    /// <see cref="Units"/>. The whole of the interesting part of PowerGrid is arithmetic --
    /// how many columns, and then where each box lands -- and arithmetic that needs a live
    /// presentation to exercise is arithmetic nobody checks. Everything here can be driven
    /// from a test with plain numbers.
    ///
    /// ## Why PowerGrid exists
    ///
    /// The request was to "specify either a quantity of columns or rows and a vertical and
    /// horizontal spacing between each tile". PowerPoint itself has no such command -- Align and Distribute
    /// work on one axis at a time, so a grid means distributing each row by hand.
    ///
    /// PowerPath will call straight into this for its auto-arrange, which is the other
    /// reason it is a class of its own rather than code inside a pane.
    /// </summary>
    internal static class GridMath
    {
        /// <summary>A column or row count that has been left to us.</summary>
        internal const int Auto = 0;

        /// <summary>
        /// How many columns and rows to use.
        ///
        /// WITH BOTH NUMBERS GIVEN, BOTH ARE OBEYED -- except that rows grow if the two
        /// together cannot hold every shape, because silently leaving shapes out of the
        /// grid would be the one outcome with no way to notice.
        ///
        /// WITH ONE GIVEN, THE OTHER FOLLOWS by division, which is what "either a quantity
        /// of columns or rows" means.
        ///
        /// WITH NEITHER GIVEN, the shape of the grid comes from the shape of the tiles and
        /// the shape of the space they go in:
        ///
        ///     columns / rows  should equal  areaAspect / cellAspect
        ///     columns * rows  should equal  count
        ///     =>  columns = sqrt(count * areaAspect / cellAspect)
        ///
        /// Nine 16:9 tiles on a 16:9 slide give sqrt(9 * 1) = 3 exactly, which is the 3x3
        /// the owner's own deck uses -- so the formula agrees with the deck it was derived
        /// from rather than merely sounding plausible.
        ///
        /// TIES GO TO THE WIDER GRID. For six tiles the candidates 3x2 and 2x3 are exactly
        /// as good by this measure and always will be: their block aspects are reciprocal
        /// about the area's, so whichever way the block is scaled to fit, the same
        /// proportion of the area is left empty. Slides are wide and reading runs
        /// left-to-right, so the wider arrangement wins.
        /// </summary>
        internal static void Shape(int count, int columns, int rows,
                                   double cellAspect, double areaAspect,
                                   out int cols, out int rws)
        {
            if (count < 1) { cols = 0; rws = 0; return; }

            if (columns > 0 && rows > 0)
            {
                cols = columns;
                rws = Math.Max(rows, Ceil(count, columns));
                return;
            }
            if (columns > 0) { cols = columns; rws = Ceil(count, columns); return; }
            if (rows > 0) { rws = rows; cols = Ceil(count, rows); return; }

            if (cellAspect <= 0) cellAspect = 1.0;
            if (areaAspect <= 0) areaAspect = 1.0;

            double ideal = Math.Sqrt(count * areaAspect / cellAspect);

            // Score every column count rather than rounding `ideal`, so that the cost of
            // an empty cell and the tie-break below get a say. Five 16:9 tiles on a 16:9
            // slide give ideal 2.236, which rounds to a TALL 2x3; scored, 2x3 and 3x2 tie
            // and the wider 3x2 wins. On a wide slide that is the better answer, and
            // rounding can never reach it.
            int best = 1;
            double bestScore = double.MaxValue;
            for (int c = 1; c <= count; c++)
            {
                int r = Ceil(count, c);
                double blockAspect = (c * cellAspect) / r;

                // How far from the available shape, measured as a ratio so that twice as
                // wide and half as wide score the same.
                double fit = Math.Abs(Math.Log(blockAspect / areaAspect));

                // Empty cells are a real cost, but a small one next to a badly shaped
                // block: 0.04 per empty cell puts about six empty cells on a par with a
                // 25% error in the aspect.
                double score = fit + 0.04 * (c * r - count);

                // Strictly less than, so the first candidate wins a tie -- and the loop
                // runs from one column upwards, so for a genuine tie that is the TALLER
                // grid. Flip the comparison and the wider one wins, which is what the
                // summary promises, so this reads `<=` on purpose.
                if (score <= bestScore) { bestScore = score; best = c; }
            }

            cols = best;
            rws = Ceil(count, best);
        }

        /// <summary>
        /// Fills in the top-left corner of every cell, in reading order -- across a row,
        /// then down to the next.
        ///
        /// The block is positioned by its CENTER, which is a deliberate departure from the
        /// rest of the Size and Position section. Everything else there anchors on the
        /// first-selected shape, on the rule that the thing you pointed at should not move.
        /// A grid cannot honour that: it re-places every shape by construction, so there
        /// is no shape that stays put, and the invariant that is left is the block's
        /// center. Keeping that where the selection already was means PowerGrid tidies in
        /// place instead of walking the arrangement across the slide.
        /// </summary>
        internal static void Place(int count, int cols,
                                   double cellW, double cellH,
                                   double gapX, double gapY,
                                   double centreX, double centreY,
                                   double[] left, double[] top)
        {
            if (count < 1 || cols < 1) return;
            int rows = Ceil(count, cols);

            double blockW = cols * cellW + (cols - 1) * gapX;
            double blockH = rows * cellH + (rows - 1) * gapY;
            double x0 = centreX - blockW / 2.0;
            double y0 = centreY - blockH / 2.0;

            for (int i = 0; i < count; i++)
            {
                int c = i % cols, r = i / cols;
                left[i] = x0 + c * (cellW + gapX);
                top[i] = y0 + r * (cellH + gapY);
            }
        }

        /// <summary>
        /// Whether a selection has been watched being BUILT -- which is what separates
        /// shapes picked one at a time from shapes box-selected all at once.
        ///
        /// `seen` is the previous reading, `now` the current one, `was` what this answered
        /// last time. Both lists are sets of shape ids; their order does not matter here,
        /// because the ORDER itself comes from ShapeRange, which was measured to preserve
        /// the order shapes were added to the selection. All this decides is whether that
        /// order means anything.
        ///
        /// Four cases, and three of them are the interesting ones:
        ///
        /// - **Nothing seen before**: not growth. An empty set is a subset of anything, so
        ///   without this the first selection ever looked at would read as a pick and every
        ///   box select would be arranged in the wrong order.
        /// - **Everything we had, and more**: a shape was added. Picked.
        /// - **Some of what we had, and no more**: a shape was taken away. LEAVES THE
        ///   ANSWER ALONE -- ctrl-clicking one back off a run you picked is still that run,
        ///   and throwing the order away there would punish a correction.
        /// - **Anything else**: a different selection. Not picked until it grows.
        /// </summary>
        internal static bool Grew(IList<int> seen, IList<int> now, bool was)
        {
            if (seen == null || seen.Count == 0) return false;
            if (now == null || now.Count == 0) return false;
            if (now.Count > seen.Count && HasAll(now, seen)) return true;
            if (now.Count < seen.Count && HasAll(seen, now)) return was;
            return false;
        }

        private static bool HasAll(IList<int> whole, IList<int> part)
        {
            foreach (int id in part) if (!whole.Contains(id)) return false;
            return true;
        }

        /// <summary>
        /// Which shape goes in which cell: the order they already read in, across a row and
        /// then down, so a grid tool TIDIES an arrangement instead of shuffling it.
        ///
        /// Rows are recognized with a tolerance of half a cell height, because shapes a
        /// human placed are never exactly level and a strict sort by Top would interleave
        /// two rows that are three points apart.
        ///
        /// THE SORT IS STABLE AND THAT IS THE WHOLE POINT FOR A PILE. Shapes that have just
        /// been inserted sit on top of each other, so every comparison below ties and the
        /// order they came in survives. `Array.Sort` would not: it is unstable, and a fresh
        /// pile would come out scrambled for no visible reason.
        ///
        /// IT IS ALSO WHY POWERPATH USES POSITION RATHER THAN THE SHAPE COLLECTION for
        /// Zoom tiles. Nothing on a tile says which section it points at -- the id is in
        /// XML the object model cannot reach -- so the arrangement has to come from where
        /// the tiles already are. Measured on the owner's own deck, the collection runs
        /// from the LAST tile to the first, so using it put the roadmap in reverse.
        /// </summary>
        internal static int[] ReadingOrder(double[] left, double[] top,
                                           double[] wide, double[] tall, int n)
        {
            double band = 0;
            for (int i = 0; i < n; i++) if (tall[i] > band) band = tall[i];
            band = band / 2.0;
            if (band <= 0) band = 1;

            var order = new int[n];
            for (int i = 0; i < n; i++) order[i] = i;

            // Insertion sort: stable, and n here is a handful of shapes.
            for (int i = 1; i < n; i++)
            {
                int key = order[i];
                double ky = top[key] + tall[key] / 2.0, kx = left[key] + wide[key] / 2.0;
                int j = i - 1;
                while (j >= 0)
                {
                    int other = order[j];
                    double oy = top[other] + tall[other] / 2.0;
                    double ox = left[other] + wide[other] / 2.0;
                    bool after = Math.Abs(oy - ky) > band ? oy > ky : ox > kx;
                    if (!after) break;
                    order[j + 1] = order[j];
                    j--;
                }
                order[j + 1] = key;
            }
            return order;
        }

        private static int Ceil(int value, int by)
        {
            if (by < 1) return value;
            return (value + by - 1) / by;
        }
    }
}
