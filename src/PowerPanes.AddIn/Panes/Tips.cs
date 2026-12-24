using System.Text;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Tooltips in PowerPoint's own shape: a name, a blank line, then paragraphs wrapped to
    /// a readable column.
    ///
    /// A WinForms ToolTip does NOT wrap -- it lays the string out as given -- so a
    /// two-sentence explanation becomes a single line most of the screen wide, nothing like
    /// the tooltips Office itself shows. The wrapping has to be done in the string, and a
    /// fixed column is what makes every tip in the pane the same width.
    /// </summary>
    internal static class Tips
    {
        /// <summary>
        /// Characters per line. PowerPoint's own run to about this.
        ///
        /// IT IS THE WHOLE ADD-IN'S TOOLTIP WIDTH, not just this class's. The orange
        /// <see cref="LoudTip"/> measured itself against a 460-pixel proposed width
        /// instead and so came out about half as wide again as every hover tip beside it
        /// -- three of them, in three different sections, before the owner said so
        /// (2026-12-04: "It seems all the orange tooltips are too wide"). One number, one
        /// wrapper, and a tip is the same shape whoever shows it.
        /// </summary>
        internal const int Columns = 44;

        /// <summary>
        /// The one tooltip every pane shares, drawn by <see cref="PaneTip"/>.
        ///
        /// It takes a theme because the padding and the font scale with the pane's button
        /// size: a tip wrapped to 44 characters at 150% in a 9pt font is a different shape
        /// from the same tip at 100%.
        /// </summary>
        internal static ToolTip New(PaneTheme theme)
        {
            return new PaneTip(theme);
        }

        /// <summary>
        /// A title with its keyboard shortcut after it, the way Office writes its own:
        /// "Bold (Ctrl+B)".
        ///
        /// IT IS A SEPARATE METHOD ON PURPOSE. An overload of Write taking the shortcut
        /// as a second string would bind the FIRST PARAGRAPH of all 114 existing tips
        /// to it -- a silent reinterpretation of every call in the pane, and the
        /// compiler would have nothing to say about it.
        ///
        /// Shortcuts are written the way Microsoft's own keyboard-shortcut page writes
        /// them, and ONLY where that page actually lists one for PowerPoint on Windows.
        /// Several commands here have none -- Strikethrough, Shadow, All caps, Small
        /// caps, Bullets, Numbering, every align and distribute, Rotate 90 and both
        /// flips -- and PowerPoint does not expose the ones it has: GetScreentipMso
        /// returns "Bold", with the ribbon appending "(Ctrl+B)" itself, so the live
        /// build cannot be asked. Inventing a plausible shortcut would be worse than
        /// leaving it off, because a tooltip is where somebody goes to find out.
        /// </summary>
        internal static string Keyed(string title, string shortcut)
        {
            return title + " (" + shortcut + ")";
        }

        internal static string Write(string title, params string[] paragraphs)
        {
            var text = new StringBuilder(title);
            foreach (string paragraph in paragraphs)
            {
                text.Append("\r\n\r\n");
                text.Append(Wrap(paragraph, Columns));
            }
            return text.ToString();
        }

        /// <summary>
        /// Breaks a paragraph at <see cref="Columns"/>. Internal because the loud tip wraps
        /// its own one-sentence text through it -- see the note on Columns.
        /// </summary>
        internal static string Wrap(string text, int columns)
        {
            var wrapped = new StringBuilder();
            int line = 0;
            foreach (string word in text.Split(' '))
            {
                if (word.Length == 0) continue;
                if (line > 0 && line + 1 + word.Length > columns) { wrapped.Append("\r\n"); line = 0; }
                else if (line > 0) { wrapped.Append(' '); line++; }
                wrapped.Append(word);
                line += word.Length;
            }
            return wrapped.ToString();
        }
    }
}
