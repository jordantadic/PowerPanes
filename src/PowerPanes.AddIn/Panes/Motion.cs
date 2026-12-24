using System;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// The numbers PowerMove writes, every one of them MEASURED against a live PowerPoint
    /// on 2026-11-27 rather than taken from memory or from a documentation page.
    ///
    /// HOW THEY WERE MEASURED, because it is worth repeating and nothing else gives the
    /// answer: the object model hands back a NUMBER and never a name, so the name has to
    /// come from the file. Set one effect per slide, save the deck as .pptx, and read the
    /// transition or animation element out of the package -- OOXML names everything. That
    /// is the same technique the comment on <see cref="VideoSegments.Ppt"/>'s
    /// MsoAnimEffectFly already recorded, and it is the only honest way to do this.
    ///
    /// TWO TRAPS IT CAUGHT, both of which a guess would have walked into:
    ///
    /// 1. **The value you set is not always the value you get.** Setting EntryEffect to
    ///    3844 reads back as 257, which is Cut. There are two blocks of transition numbers
    ///    -- a legacy one around 256-2820 and a modern one around 3844-3956 -- and they
    ///    overlap in meaning. Wipe is in the OLD block (2817) while Fade is in the new one
    ///    (3849), which no amount of reasoning would have produced.
    /// 2. **Morph is 3954, and it is not near the other common transitions at all.** It
    ///    writes a p159 element, so it is a 2015-and-later addition bolted onto the end.
    ///
    /// A full scan of 0-4400 found 154 distinct transitions. Only the ones PowerMove offers
    /// are named here; the probe decks are not kept, because re-running the probe is the
    /// thing that proves the answer, not a file sitting beside it.
    /// </summary>
    internal static class Motion
    {
        // ---------------- transitions (PpEntryEffect) ----------------

        internal const int TransitionNone = 0;
        internal const int TransitionFade = 3849;        // <p:fade/>
        internal const int TransitionMorph = 3954;       // <p159:morph option="byObject"/>

        /// <summary>
        /// Push and Wipe, by the direction written into the file. The OOXML attribute is
        /// the direction the PICTURE moves, which is the opposite of the direction
        /// PowerPoint's own Effect Options names it after: a push whose slides travel right
        /// is the one the ribbon calls "From Left". <see cref="PushFrom"/> and
        /// <see cref="WipeFrom"/> do that flip in one place so nothing else has to think
        /// about it.
        /// </summary>
        internal const int PushMovesDown = 3852;
        internal const int PushMovesLeft = 3853;         // <p:push/>, no dir attribute
        internal const int PushMovesRight = 3854;
        internal const int PushMovesUp = 3855;

        internal const int WipeMovesLeft = 2817;         // <p:wipe/>, no dir attribute
        internal const int WipeMovesUp = 2818;
        internal const int WipeMovesRight = 2819;
        internal const int WipeMovesDown = 2820;

        /// <summary>Which edge the new slide comes IN from. Matches the ribbon's wording.</summary>
        internal enum From { Left, Top, Right, Bottom }

        internal static int PushFrom(From edge)
        {
            switch (edge)
            {
                case From.Left: return PushMovesRight;
                case From.Right: return PushMovesLeft;
                case From.Top: return PushMovesDown;
                default: return PushMovesUp;
            }
        }

        internal static int WipeFrom(From edge)
        {
            switch (edge)
            {
                case From.Left: return WipeMovesRight;
                case From.Right: return WipeMovesLeft;
                case From.Top: return WipeMovesDown;
                default: return WipeMovesUp;
            }
        }

        /// <summary>Reads a transition number back as a family and an edge, for the pane.</summary>
        internal static bool IsPush(int effect)
        {
            return effect >= PushMovesDown && effect <= PushMovesUp;
        }

        internal static bool IsWipe(int effect)
        {
            return effect >= WipeMovesLeft && effect <= WipeMovesDown;
        }

        internal static bool IsMorph(int effect)
        {
            // byObject, byWord and byChar are 3954-3956. The pane only writes byObject, but
            // it must RECOGNIZE all three or a deck somebody set up by hand reads as blank.
            return effect >= 3954 && effect <= 3956;
        }

        internal static From EdgeOf(int effect)
        {
            if (effect == PushMovesRight || effect == WipeMovesRight) return From.Left;
            if (effect == PushMovesLeft || effect == WipeMovesLeft) return From.Right;
            if (effect == PushMovesDown || effect == WipeMovesDown) return From.Top;
            return From.Bottom;
        }

        // ---------------- animations (MsoAnimEffect) ----------------

        // Measured: for ids 1-31 the MsoAnimEffect value and the OOXML presetID are the
        // same number, and they part company after that -- 39 writes presetID 42 and 42
        // writes presetID 47. So an id above 31 cannot be reasoned about at all.
        internal const int EffectAppear = 1;             // presetID 1
        internal const int EffectFly = 2;                // presetID 2
        internal const int EffectFade = 10;              // presetID 10
        internal const int EffectWipe = 22;              // presetID 22

        /// <summary>
        /// FLOAT IN HAS ONLY TWO DIRECTIONS, and that is PowerPoint's limit, not ours.
        /// It is two separate effects rather than one with a direction: Float Up is
        /// presetID 42 (Ascend) and Float Down is presetID 47 (Descend). There is no
        /// Float In from the left or the right to offer, so those two buttons are disabled
        /// for it rather than quietly doing nothing.
        /// </summary>
        internal const int EffectFloatUp = 39;           // presetID 42, Ascend
        internal const int EffectFloatDown = 42;         // presetID 47, Descend

        /// <summary>
        /// MsoAnimDirection, as accepted by Effect.EffectParameters.Direction, with the
        /// OOXML presetSubtype each one produced. The subtype is a bit field -- the
        /// diagonals are sums of two of these -- which is what makes the set coherent:
        /// 3 = 1|2, 6 = 2|4, 9 = 1|8, 12 = 4|8 all came back as real diagonals.
        ///
        /// Direction 3 is PowerPoint's own default for Fly In, and the default Fly In in
        /// the gallery is From Bottom.
        /// </summary>
        internal const int DirectionFromTop = 1;         // subtype 1
        internal const int DirectionFromRight = 2;       // subtype 2
        internal const int DirectionFromBottom = 3;      // subtype 4, the default
        internal const int DirectionFromLeft = 4;        // subtype 8

        internal static int DirectionFor(From edge)
        {
            switch (edge)
            {
                case From.Left: return DirectionFromLeft;
                case From.Top: return DirectionFromTop;
                case From.Right: return DirectionFromRight;
                default: return DirectionFromBottom;
            }
        }

        internal static From EdgeOfDirection(int direction)
        {
            switch (direction)
            {
                case DirectionFromTop: return From.Top;
                case DirectionFromRight: return From.Right;
                case DirectionFromLeft: return From.Left;
                default: return From.Bottom;
            }
        }

        // ---------------- timing (MsoAnimTriggerType) ----------------

        internal const int TriggerOnClick = 1;
        internal const int TriggerWithPrevious = 2;
        internal const int TriggerAfterPrevious = 3;

        /// <summary>
        /// Clicking the shape itself. MEASURED 2026-11-30: this is the trigger PowerPoint
        /// puts on the Pause it pairs with every inserted video, and it is why that Pause
        /// is not in the main sequence at all.
        /// </summary>
        internal const int TriggerOnShapeClick = 4;

        // ---------------- the video Play and Pause effects ----------------

        internal const int EffectMediaPlay = 83;

        /// <summary>
        /// MEASURED 2026-11-30, by inserting a real video into a windowless presentation
        /// and reading the slide's timeline back. An earlier note in this project refused
        /// to write this number down without measuring it, which was right; the
        /// measurement is now here.
        ///
        /// IT LIVES IN AN InteractiveSequence, NOT THE MAIN SEQUENCE. PowerPoint pairs
        /// every inserted video with one Pause whose trigger is a click on the video
        /// itself -- the "Trigger: click on ..." group in the Animation Pane. A sweep of
        /// MainSequence finds nothing to remove however long it waits, which is exactly
        /// the bug this constant was added to fix.
        /// </summary>
        internal const int EffectMediaPause = 84;

        /// <summary>Measured with the other two: 83, 84 and 85 are Play, Pause and Stop.</summary>
        internal const int EffectMediaStop = 85;

        // ---------------- which FAMILY an effect belongs to ----------------

        /// <summary>
        /// Entrance, emphasis, exit, motion path or media -- the four colors of
        /// PowerPoint's own gallery, plus the blue it uses for media.
        /// </summary>
        internal enum EffectClass { Entrance, Emphasis, Exit, MotionPath, Media }

        /// <summary>
        /// MEASURED 2026-12-01, not reasoned about. Seventy effects were added by id to a
        /// windowless presentation, the file was saved, and `presetClass` was read out of
        /// the saved XML for each one in order. The boundaries are sharp:
        ///
        /// | EffectType | presetClass |
        /// |---|---|
        /// | 1-53, except 52 | `entr` |
        /// | **52** | `emph` |
        /// | 54-82 | `emph` |
        /// | 83, 84, 85 | media -- Play, Pause, Stop |
        /// | 86 and up | `path` |
        ///
        /// **52 IS A REAL OUTLIER AND NOT A TRANSCRIPTION SLIP.** It sits in the middle of
        /// the entrance block and writes `presetID="36" presetClass="emph"`. A range check
        /// written from the shape of the table rather than from the table itself would get
        /// exactly one effect wrong, silently, for ever -- which is the sort of thing that
        /// is never found afterwards because nobody can say which effect 52 is.
        ///
        /// EXIT IS NOT IN THIS TABLE because it is not an id: an exit is an entrance id
        /// with Effect.Exit set, measured 2026-11-30. So the flag is asked first.
        /// </summary>
        internal static EffectClass ClassOf(int type, bool exit)
        {
            if (type >= EffectMediaPlay && type <= EffectMediaStop) return EffectClass.Media;
            if (exit) return EffectClass.Exit;
            if (type >= 86) return EffectClass.MotionPath;
            if (type == 52 || (type >= 54 && type <= 82)) return EffectClass.Emphasis;
            return EffectClass.Entrance;
        }

        // ---------------- the five effects this project draws ----------------

        /// <summary>
        /// ONE TABLE, ONE PANE NOW. These were private to the PowerMove pane's Animations
        /// section until PowerPlay needed exactly the same five effects and the same names
        /// for them; that section has since been removed and PowerPlay is the only caller
        /// left, but the table stays here rather than moving into it. Two copies of
        /// a vocabulary is how a Fly In in one pane becomes a Fly in the other, and this
        /// project has a standing rule against a second copy of anything that has to stay
        /// current.
        /// </summary>
        internal static readonly int[] EffectIds =
        {
            EffectAppear, EffectFade, EffectFly, EffectFloatUp, EffectWipe
        };

        internal static readonly string[] EntranceNames =
        {
            "Appear", "Fade", "Fly In", "Float In", "Wipe"
        };

        /// <summary>
        /// PowerPoint's own words for the exit halves, which are not simply the entrance
        /// names with "Out" bolted on -- the exit of Appear is Disappear. Worth matching,
        /// because the owner reads these names against the Animation Pane and the ribbon
        /// gallery, and a name of our own invention would be one more thing to translate.
        /// </summary>
        internal static readonly string[] ExitNames =
        {
            "Disappear", "Fade Out", "Fly Out", "Float Out", "Wipe Out"
        };

        /// <summary>Which of the five have a direction, and how many ways it goes.</summary>
        internal const int FlyItem = 2;
        internal const int FloatItem = 3;
        internal const int WipeItem = 4;

        /// <summary>MsoTriState, which is -1 and 0 and never true and false.</summary>
        internal const int MsoTrue = -1;
        internal const int MsoFalse = 0;
    }
}
