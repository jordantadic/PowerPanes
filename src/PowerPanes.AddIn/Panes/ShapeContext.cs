using System;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// One reading of what is selected, handed to every section.
    ///
    /// The sections never go looking for the selection themselves. The pane reads it once
    /// per poll and passes this round, so all four sections are describing the same instant
    /// -- and so a section can be written and reasoned about without knowing how selection
    /// works.
    /// </summary>
    internal class ShapeContext
    {
        /// <summary>
        /// PowerPoint itself. Carried because the Shapes section needs it with NOTHING
        /// selected, which is exactly when Range is null and there is no shape to reach
        /// it through.
        /// </summary>
        internal dynamic Application;

        /// <summary>The ShapeRange, which is what every write goes through.</summary>
        internal dynamic Range;

        /// <summary>The first shape, which is what every read comes from.</summary>
        internal dynamic First;

        internal int Count;
        internal string Caption = string.Empty;

        /// <summary>False when nothing useful is selected; every section grays out.</summary>
        internal bool HasSelection;

        /// <summary>
        /// Whether the shape can hold text at all. A group answers 0 and then returns NULL
        /// from TextFrame2 rather than raising, so a section that does not ask this first
        /// reads nothing and shows zeroes as though they were real margins.
        /// </summary>
        internal bool HasTextFrame;

        internal bool IsGroup;

        /// <summary>
        /// Whether arrowheads mean anything. A rectangle reports EndArrowheadStyle as 2
        /// (Triangle) and always has -- it is the stored default, not something the shape
        /// draws -- so a pane that shows the arrow rows for everything tells people their
        /// rectangle has an arrow on it. Only lines, connectors and freeforms have ends.
        /// </summary>
        internal bool CanHaveArrowheads;

        /// <summary>The slide, in points. Read once by the pane so no section asks twice.</summary>
        internal double SlideWidth = 960;
        internal double SlideHeight = 540;

        /// <summary>The deck's ten theme colors, in the order the color grid shows them.</summary>
        internal System.Drawing.Color[] ThemeColors;

        /// <summary>
        /// The slide itself, and what is on it. PowerMove needs these and PowerProperties
        /// does not: a transition belongs to the SLIDE, not to anything selected on it, so
        /// its section has to work with nothing selected at all. Left null by the panes
        /// that have no use for it, which is why everything reading them tests first.
        /// </summary>
        internal dynamic Slide;
        internal int SlideIndex;

        /// <summary>How many slides are selected, which is what Merge Scenes works on.</summary>
        internal int SelectedSlides;

        /// <summary>The one video on this slide, if there is exactly one.</summary>
        internal dynamic Video;

        internal static ShapeContext Empty()
        {
            return new ShapeContext { HasSelection = false, Caption = "Select an object" };
        }

        /// <summary>
        /// True when the two readings describe the same selection in the same state, so the
        /// pane can leave the boxes alone. Each section decides what "same" means for the
        /// properties it shows; this only covers what the context itself carries.
        /// </summary>
        internal bool SameAs(ShapeContext other)
        {
            return other != null
                   && other.HasSelection == HasSelection
                   && other.Count == Count
                   && other.Caption == Caption
                   && other.HasTextFrame == HasTextFrame
                   && other.IsGroup == IsGroup;
        }
    }

    /// <summary>
    /// A section that wants a control of its own in its HEADER, beside the title.
    ///
    /// Optional, and asked for by casting rather than added to IFormatSection, so a
    /// section that has nothing to put there says nothing about it.
    /// </summary>
    internal interface ISectionHeader
    {
        System.Windows.Forms.Control HeaderControl { get; }
    }

    /// <summary>What the pane needs from a section, and all it needs.</summary>
    internal interface IFormatSection
    {
        /// <summary>Shows the selection. Called on every poll, so it must be cheap.</summary>
        void Read(ShapeContext context);

        /// <summary>
        /// False hides the whole section -- a Text Box section on a group, say. Asked after
        /// every Read.
        /// </summary>
        bool AppliesTo(ShapeContext context);
    }
}
