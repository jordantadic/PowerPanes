using System;
using System.Collections.Generic;
using System.Text;

namespace PowerPanes.AddIn.Roadmap
{
    /// <summary>
    /// One section: a name, the bullets its OPENING slide carries, and the bullets its
    /// CLOSING slide carries.
    ///
    /// Named after their position, not their content (owner, 2026-12-01: "to keep things
    /// more general"). Opening with topics and closing with benefits is one
    /// good use of these two slides and not the only one -- agenda and recap, problem and
    /// result, before and after. "Opening" says what the slide IS; "Topics" said what
    /// one presenter puts on it.
    /// </summary>
    internal class Section
    {
        internal string Name = string.Empty;
        internal readonly List<string> Opening = new List<string>();
        internal readonly List<string> Closing = new List<string>();
    }

    /// <summary>
    /// Turns what somebody types into the PowerPath box into a list of sections.
    ///
    /// DELIBERATELY FREE OF POWERPOINT, so the whole of the parsing can be driven from
    /// tools/check-roadmap.ps1 with plain strings.
    ///
    /// ## Why an outline and not a form
    ///
    /// The owner asked whether a form to capture the sections and their bullets would make
    /// sense. The example deck this is modeled on answers it: its body text is already
    /// find-and-replace tokens, by choice. So the content
    /// is OPTIONAL here: type nothing but names and PowerPath writes tokens of the same
    /// shape; type an outline and it writes that instead. A form would have been one
    /// presenter's workflow pressed into a tool meant for the general public, and it would
    /// still have had to produce tokens for anyone who skipped it.
    ///
    /// ## The syntax, which is two characters
    ///
    ///     Assembly Performance          a line on its own starts a section
    ///     - Large design review         a bullet for the OPENING slide
    ///     - Simplified configurations
    ///     = Faster opens                a bullet for the CLOSING slide
    ///     = Less rework
    ///
    /// `*` and `•` are accepted for topics and `+` for benefits, because those are what
    /// people paste out of other documents. Indentation is ignored entirely rather than
    /// being made to mean something -- it is the thing that differs most between whatever
    /// the text was copied from, and a rule that depends on it fails silently.
    /// </summary>
    internal static class Outline
    {
        private const string OpeningMarks = "-*•·–—";
        private const string ClosingMarks = "=+>▸";

        /// <summary>Four slides a section: title, opening, video, closing.</summary>
        internal const int SlidesPerSection = 4;

        internal static List<Section> Parse(string text)
        {
            var sections = new List<Section>();
            if (string.IsNullOrEmpty(text)) return sections;

            foreach (string raw in text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n'))
            {
                string line = raw.Trim();
                if (line.Length == 0) continue;

                char mark = line[0];
                bool opening = OpeningMarks.IndexOf(mark) >= 0;
                bool closing = ClosingMarks.IndexOf(mark) >= 0;

                if (!opening && !closing)
                {
                    var section = new Section { Name = line };
                    sections.Add(section);
                    continue;
                }

                // A BULLET BEFORE ANY SECTION IS DROPPED, not turned into one. It happens
                // when a list is pasted without its heading, and inventing a section named
                // after its first bullet would bury that mistake in four slides rather
                // than showing it in the count the dialog prints.
                if (sections.Count == 0) continue;

                string body = line.Substring(1).Trim();
                if (body.Length == 0) continue;

                if (opening) sections[sections.Count - 1].Opening.Add(body);
                else sections[sections.Count - 1].Closing.Add(body);
            }

            return sections;
        }

        /// <summary>
        /// How many slides <paramref name="sections"/> will make, the Roadmap slide
        /// included. The dialog shows this as you type: a count is the only confirmation
        /// that means anything before something writes forty slides into a deck.
        /// </summary>
        internal static int SlideCount(int sections)
        {
            return sections < 1 ? 0 : sections * SlidesPerSection + 1;
        }

        /// <summary>
        /// The find-and-replace token for a line somebody did not supply, in the shape the
        /// example deck uses: SECTION_01_opening_01, SECTION_01_closing_01.
        ///
        /// SECTION, not SCENE, which is another common name for them.
        /// PowerPanes says Section throughout because that is PowerPoint's word, and a
        /// token is read by whoever opens the deck.
        /// </summary>
        internal static string Token(int sectionNumber, string kind, int index)
        {
            return "SECTION_" + Two(sectionNumber) + "_" + kind + "_" + Two(index);
        }

        private static string Two(int n)
        {
            return n < 10 ? "0" + n : n.ToString();
        }

        /// <summary>
        /// The lines to put on a slide: what was typed, or three tokens if nothing was.
        /// Three because that is what reads as a list, and because a presenter deleting a
        /// spare line is a cheaper mistake than one who never notices the list is short.
        /// </summary>
        internal static List<string> LinesOr(List<string> supplied, int sectionNumber, string kind)
        {
            if (supplied != null && supplied.Count > 0) return supplied;
            var tokens = new List<string>();
            for (int i = 1; i <= 3; i++) tokens.Add(Token(sectionNumber, kind, i));
            return tokens;
        }

        /// <summary>What the dialog shows in an empty box, which is also the only documentation anybody reads.</summary>
        internal static string Sample
        {
            get
            {
                // THE OWNER'S OWN WORDING (2026-12-02). It was a plausible example deck --
                // Assembly Performance, Drawing Automation -- and his is better for the job
                // the box actually does: every line says what it IS, so the syntax needs no
                // decoding, and four sections show that a bare name on a line is enough.
                var text = new StringBuilder();
                text.AppendLine("SECTION 01");
                text.AppendLine("- Opening bullet 01");
                text.AppendLine("- Opening bullet 02");
                text.AppendLine("= Closing bullet 01");
                text.AppendLine("= Closing bullet 02");
                text.AppendLine();
                text.AppendLine("SECTION 02");
                text.AppendLine("SECTION 03");
                text.AppendLine("SECTION 04");
                return text.ToString();
            }
        }
    }
}
