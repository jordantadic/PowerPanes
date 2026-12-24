using System;
using System.Collections.Generic;
using PowerPanes.AddIn.Panes;
using PowerPanes.AddIn.VideoSegments;

namespace PowerPanes.AddIn.Roadmap
{
    /// <summary>
    /// Sizes and arranges the Section Zoom tiles on the Roadmap slide, after PowerPoint
    /// has inserted them.
    ///
    /// ## Why this exists as a separate press
    ///
    /// A zoom tile cannot be created from code (see <see cref="RoadmapCommand"/>), so the
    /// one thing PowerPath cannot do is make them. PowerPoint's own Insert &gt; Zoom &gt;
    /// Section Zoom drops them in a pile at whatever size it likes; this is the part that
    /// was worth automating anyway.
    ///
    /// **Everything a tile needs here does work on it**, measured 2026-12-01: `Left`,
    /// `Top`, `Width`, `Height`, `LockAspectRatio`, `ZOrder` and `Name` all read and write
    /// on a `Type = -2` shape.
    ///
    /// ## THE ORDER COMES FROM WHERE THE TILES ALREADY ARE
    ///
    /// Nothing on a tile says which section it points at: the id lives in XML the object
    /// model cannot reach, and `ActionSettings` is empty on one. So the order has to be
    /// recovered from the slide, and it is read the way the slide reads -- across a row,
    /// then down.
    ///
    /// **The shape collection's order is NOT that order.** The first version of this used
    /// it, on the reasoning that the Section Zoom dialog inserts in deck order. Run against
    /// the owner's own deck it laid the roadmap out BACKWARDS, tile nine top-left: that
    /// collection runs from the last tile to the first. Position order is right there, is
    /// right for tiles PowerPoint has just arranged itself, and -- because the sort is
    /// stable -- falls back to collection order for tiles genuinely stacked on one spot.
    /// </summary>
    internal static class TileCommand
    {
        /// <summary>
        /// What the object model reports for a shape it does not recognize, which on this
        /// slide means a Zoom. Nothing else in a generated roadmap is Type -2, and a
        /// stricter test is not available: there is no Zoom type, no Zoom property, and
        /// `HasChart`/`HasTable`/`HasSmartArt` are all false on one.
        /// </summary>
        private const int UnknownShape = -2;

        /// <summary>
        /// The gap between tiles, as a share of the slide width. The owner's deck uses
        /// half an inch on a twenty-inch slide, which is this exactly -- taken from the
        /// deck rather than picked.
        /// </summary>
        private const double GapShare = 0.5 / 20.0;

        /// <summary>
        /// The smallest margin left around the block, as a share of the slide's SHORTER
        /// side. The example deck's margins are 2.0 in across and 0.906 in down, which are
        /// not one number: he sized the tiles by width and let the vertical margin fall
        /// out. A single minimum applied to both axes is the general form of that, and it
        /// cannot overflow the slide on a deck shaped differently.
        /// </summary>
        private const double MarginShare = 0.05;

        internal static string Run(dynamic app)
        {
            dynamic slide = Ppt.ActiveSlide(app);
            dynamic presentation = slide.Parent;

            List<dynamic> tiles = Tiles(slide);
            if (tiles.Count == 0)
                throw new CommandException(
                    "There are no Zoom tiles on this slide.\n\n"
                    + "PowerPoint will not let an add-in create one, so that step is yours:\n\n"
                    + "  Insert > Zoom > Section Zoom, tick the sections, click Insert.\n\n"
                    + "Then press this again and they will be sized and laid out.");

            double slideW = (double)(float)presentation.PageSetup.SlideWidth;
            double slideH = (double)(float)presentation.PageSetup.SlideHeight;
            double aspect = slideW / slideH;

            int cols, rows;
            GridMath.Shape(tiles.Count, GridMath.Auto, GridMath.Auto, aspect, aspect,
                           out cols, out rows);

            double gap = slideW * GapShare;
            double margin = Math.Min(slideW, slideH) * MarginShare;

            // A TILE IS THE SHAPE OF THE SLIDE, because it shows a slide. So the cell is
            // whichever of the two limits binds, and the other axis keeps the slack --
            // which is how the example deck ends up with unequal margins.
            double byWidth = (slideW - 2 * margin - (cols - 1) * gap) / cols;
            double byHeight = (slideH - 2 * margin - (rows - 1) * gap) / rows;
            double cellW = Math.Min(byWidth, byHeight * aspect);
            double cellH = cellW / aspect;
            if (cellW <= 1 || cellH <= 1)
                throw new CommandException(
                    "There is no room for " + tiles.Count + " tiles on a slide this size.");

            // Where each tile IS, so the order it ends up in is the order it reads in now.
            var wasLeft = new double[tiles.Count];
            var wasTop = new double[tiles.Count];
            var wasWide = new double[tiles.Count];
            var wasTall = new double[tiles.Count];
            for (int i = 0; i < tiles.Count; i++)
            {
                wasLeft[i] = Convert.ToDouble(tiles[i].Left);
                wasTop[i] = Convert.ToDouble(tiles[i].Top);
                wasWide[i] = Convert.ToDouble(tiles[i].Width);
                wasTall[i] = Convert.ToDouble(tiles[i].Height);
            }
            int[] order = GridMath.ReadingOrder(wasLeft, wasTop, wasWide, wasTall, tiles.Count);

            var left = new double[tiles.Count];
            var top = new double[tiles.Count];
            GridMath.Place(tiles.Count, cols, cellW, cellH, gap, gap,
                           slideW / 2.0, slideH / 2.0, left, top);

            Edits.NewUndoEntry(app, "PowerPath tiles");
            for (int cell = 0; cell < tiles.Count; cell++)
            {
                dynamic tile = tiles[order[cell]];
                int i = cell;
                // The aspect lock has to come off first: a tile arrives locked, and
                // setting Width on a locked shape drags Height with it, so the second
                // write would be fighting the first.
                Om.Write("unlocking a tile", delegate { tile.LockAspectRatio = 0; });
                tile.Width = (float)cellW;
                tile.Height = (float)cellH;
                tile.Left = (float)left[i];
                tile.Top = (float)top[i];
                Om.Write("relocking a tile", delegate { tile.LockAspectRatio = -1; });

                // NO ZOOM BORDER -- AND Line.Visible = msoFalse DOES NOT DO IT.
                //
                // Shape.Line on a Type -2 zoom really does map to the tile's own border:
                // setting a color and a weight writes <a:solidFill><a:srgbClr val="FF0000"/>
                // into the zoom's p166:spPr, measured in the saved file. That much was
                // right, and it is why the first version of this line looked correct.
                //
                // **Turning it OFF is a silent no-op.** `Line.Visible = 0` reads back as
                // msoTrue afterwards and the saved XML is byte-identical to the file with
                // the border on. The owner found it the only way it can be found: his
                // borders were still there. Measured on four more levers -- Visible twice,
                // DashStyle then Visible, Weight, Transparency -- only two write anything,
                // and Transparency is the one that makes the border INVISIBLE rather than
                // merely thin: it writes <a:alpha val="0"/> on the line color.
                //
                // So the checkbox in PowerPoint's own Zoom tab stays ticked and nothing is
                // drawn, which is the part that matters.
                Om.Write("clearing a tile's border", delegate { tile.Line.Transparency = 1f; });
            }

            Log.Write(string.Format("PowerPath: {0} tiles as {1} x {2}, {3} x {4}pt, gap {5}pt",
                                    tiles.Count, cols, rows, Math.Round(cellW, 1),
                                    Math.Round(cellH, 1), Math.Round(gap, 1)));

            // NO REPORT, SO NO MESSAGE BOX. The owner: "we can skip this prompt because
            // it's such an obvious visual result" -- the tiles visibly jump into a grid,
            // and a dialog saying so is a click that tells you what you are looking at.
            // What the prompt used to say about PowerGrid lives in the button's tooltip,
            // where somebody who wants it will look.
            return null;
        }

        /// <summary>
        /// Every Zoom on a slide. Shared with <see cref="Progress"/>, which asks the same
        /// question of a slide during a show -- one definition of "what is a tile", so the
        /// two can never disagree about which shapes the roadmap is made of.
        /// </summary>
        internal static List<dynamic> Tiles(dynamic slide)
        {
            var tiles = new List<dynamic>();
            dynamic shapes = slide.Shapes;
            for (int i = 1; i <= (int)shapes.Count; i++)
            {
                dynamic shape = shapes[i];
                int type;
                if (Om.TryInt(delegate { return shape.Type; }, out type) && type == UnknownShape)
                    tiles.Add(shape);
            }
            return tiles;
        }
    }
}
