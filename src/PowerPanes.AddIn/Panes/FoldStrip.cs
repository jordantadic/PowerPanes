using System;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Collapse all and Expand all, at the LEFT end of a pane's caption row, opposite the
    /// panes drop-down.
    ///
    /// The owner, 2026-12-24: "I want to add similar buttons to the top-left of every
    /// PowerPanes Pane (opposite from the pane toggle drop-down) so that you can quickly
    /// collapse/expand all sections."
    ///
    /// WHAT THEY FOLD IS WHATEVER THE PANE IS MADE OF. PowerProperties and PowerMove are
    /// stacks of sections. PowerLayers has none, but it has had this same pair for its
    /// GROUPS since it was built, one row lower -- so there they moved up here rather than
    /// gaining a twin. PowerPlay has neither sections nor groups and so has no buttons: a
    /// pair that could never do anything would be worse than their absence.
    /// </summary>
    internal sealed class FoldStrip : IconStrip
    {
        /// <summary>The logical cell, matching the height of the panes drop-down.</summary>
        private const int LogicalCell = 20;

        internal FoldStrip(PaneTheme theme, ToolTip tip, string collapseTip, string expandTip,
                           Action<bool> fold) : base(theme)
        {
            ShowsSelection = false;
            Cell = LogicalCell;
            SetItems(tip,
                Icon.CollapseAll, Tips.Write("Collapse all", collapseTip),
                Icon.ExpandAll, Tips.Write("Expand all", expandTip));
            Picked += delegate (IconStrip strip, int index) { fold(index == 1); };
        }

        /// <summary>
        /// The two tips for a pane that is a stack of sections, which is said the same way
        /// in both of them.
        /// </summary>
        internal static FoldStrip ForSections(PaneTheme theme, ToolTip tip, Action<bool> fold)
        {
            return new FoldStrip(theme, tip,
                "Folds every section in this pane down to its title.",
                "Opens every section in this pane.", fold);
        }

        /// <summary>Puts it at the left end of a caption row of the given height.</summary>
        internal void Place(PaneTheme theme, int captionHeight)
        {
            Location = new System.Drawing.Point(theme.S(6), Math.Max(0, (captionHeight - Height) / 2));
        }
    }
}
