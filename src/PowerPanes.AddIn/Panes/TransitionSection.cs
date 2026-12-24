using System;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// The five transitions worth having, their direction, how long they take, and what
    /// moves the deck on.
    ///
    /// FIVE, NOT A HUNDRED AND FIFTY-FOUR. A full scan of the object model found 154
    /// distinct transitions on this build. PowerPoint shows all of them in a gallery that
    /// is three rows deep and is, in practice, a menu of ways to make a deck look worse.
    /// None, Morph, Fade, Push and Wipe are the ones a technical presenter actually uses,
    /// and a pane that offers five is faster than a gallery that offers 154.
    ///
    /// THE NUMBERS ARE IN <see cref="Motion"/> AND THEY WERE MEASURED. Read that file
    /// before changing one; Wipe and Fade are not even in the same block of the enum.
    /// </summary>
    internal class TransitionSection : LabeledSection
    {
        private const int EffectNone = 0;
        private const int EffectMorph = 1;
        private const int EffectFade = 2;
        private const int EffectPush = 3;
        private const int EffectWipe = 4;

        private const int FieldW = 54;
        private const int StripCell = 22;

        private readonly IconStrip _effects;
        private readonly IconStrip _from;
        private readonly DimField _duration;
        private readonly IconStrip _advance;     // two independent toggles, not a choice
        private readonly DimField _after;

        private const int OnClickItem = 0;
        private const int AfterItem = 1;

        private ShapeContext _context = ShapeContext.Empty();
        private bool _writing;

        internal TransitionSection(PaneTheme theme) : base(theme)
        {
            // ROYAL BLUE, at the owner's request (2026-11-30). Color here is doing the
            // same job it does on the animation rows: these are the same drawings the
            // Animations section uses -- a fade is a fade -- and the accent is what says
            // at a glance that this one applies to the whole SLIDE rather than to a shape.
            _effects = new IconStrip(theme) { Tint = theme.Accent, TintIdle = theme.AccentDim };
            _effects.SetItems(Tip,
                Icon.EffectNone, Tips.Write("None",
                    "The slide simply appears, which is the right answer more often than"
                    + " the gallery suggests."),
                Icon.EffectMorph, Tips.Write("Morph",
                    "Anything on both slides slides, grows, or turns from where it was to"
                    + " where it is now.",
                    "It matches shapes up by NAME when the names start with !! -- which is"
                    + " exactly what PowerName is for."),
                Icon.EffectFade, Tips.Write("Fade",
                    "The old slide dissolves into the new one. The safe one."),
                Icon.EffectPush, Tips.Write("Push",
                    "The new slide shoves the old one off the screen.",
                    "Pick which edge it comes from on the From row."),
                Icon.EffectWipe, Tips.Write("Wipe",
                    "The new slide is uncovered from one edge, with the old one staying"
                    + " put behind it.",
                    "Pick which edge it starts from on the From row."));
            _effects.Picked += delegate (IconStrip strip, int index) { SetEffect(index); };
            AddRow("Effect", _effects);

            _from = new IconStrip(theme);
            _from.SetItems(Tip,
                Icon.FromLeft, FromTip("left"),
                Icon.FromTop, FromTip("top"),
                Icon.FromRight, FromTip("right"),
                Icon.FromBottom, FromTip("bottom"));
            _from.Picked += delegate (IconStrip strip, int index) { SetFrom(index); };
            AddRow("From", _from);

            _duration = new DimField(theme)
                { IsPlain = true, Step = 0.05, StepFine = 0.01, StepCoarse = 0.25 };
            _duration.Committed += delegate { SetDuration(); };
            _duration.SetTip(Tip, Tips.Write("Duration",
                "How long the transition takes, in seconds.",
                "Scroll the wheel or press the arrow keys to change it by 0.05. Hold Ctrl"
                + " for 0.25."));
            var durationRow = new RowStack(theme);
            durationRow.Add(_duration, FieldW);
            durationRow.AddSpacer();
            AddRow("Duration", durationRow);

            // TWO TOGGLES, NOT A CHOICE. A slide can advance on a click AND after a time --
            // that is PowerPoint's own behavior, and whichever comes first wins -- so
            // these must not be a single-selection strip.
            _advance = new IconStrip(theme) { MultiToggle = true, Cell = StripCell };
            _advance.SetItems(Tip,
                Icon.StartOnClick, Tips.Write("On mouse click",
                    "A click moves the deck on. Normally left on.",
                    "Switching it off and setting a time is how a deck runs itself."),
                Icon.StartAfter, Tips.Write("After a time",
                    "The slide moves on by itself once the time beside this has passed.",
                    "Leave the click on as well and whichever happens first wins, which is"
                    + " what you want for a deck that must not strand you."));
            _advance.Picked += delegate (IconStrip strip, int index) { SetAdvance(index); };

            _after = new DimField(theme)
                { IsPlain = true, Step = 1, StepFine = 0.5, StepCoarse = 5 };
            _after.Committed += delegate { SetAfterTime(); };
            _after.SetTip(Tip, Tips.Write("After",
                "How long this slide stays up before moving on by itself, in seconds.",
                "It does nothing until the clock button beside it is on."));

            var advanceRow = new RowStack(theme);
            advanceRow.Add(_advance, _advance.PreferredLength);
            advanceRow.Add(_after, FieldW);
            advanceRow.AddSpacer();
            AddRow("Advance", advanceRow);
        }

        private static string FromTip(string edge)
        {
            return Tips.Write("From " + edge,
                "The new slide comes in from the " + edge + " edge.",
                "This is the edge it arrives FROM, which is the opposite of the way the"
                + " picture travels -- the same wording PowerPoint's own Effect Options"
                + " menu uses, checked against it rather than assumed.",
                "Only Push and Wipe have a direction, so these are gray for the others.");
        }

        /// <summary>A transition belongs to the slide, so this applies whenever there is one.</summary>
        public override bool AppliesTo(ShapeContext context)
        {
            return context.Slide != null;
        }

        public override void Read(ShapeContext context)
        {
            if (_writing) return;
            _context = context;
            if (context.Slide == null) { SetEnabled(false); return; }

            SetEnabled(true);
            dynamic transition;
            try { transition = context.Slide.SlideShowTransition; }
            catch (Exception ex) { Log.Write("reading the transition: " + ex.Message); return; }

            int effect;
            if (!Om.TryInt(delegate { return transition.EntryEffect; }, out effect))
            {
                _effects.SelectedIndex = -1;
                return;
            }

            _effects.SelectedIndex = IndexOf(effect);

            bool directional = Motion.IsPush(effect) || Motion.IsWipe(effect);
            _from.Enabled = directional;
            _from.SelectedIndex = directional ? (int)Motion.EdgeOf(effect) : -1;

            double seconds;
            _duration.Value = Om.TryNumber(delegate { return transition.Duration; }, out seconds)
                              ? Units.FormatPlain(seconds) : string.Empty;

            double onClick;
            if (Om.TryNumber(delegate { return transition.AdvanceOnClick; }, out onClick))
                _advance.SetOn(OnClickItem, onClick != 0);

            double onTime;
            bool timed = Om.TryNumber(delegate { return transition.AdvanceOnTime; }, out onTime)
                         && onTime != 0;
            _advance.SetOn(AfterItem, timed);

            double advanceTime;
            _after.Value = Om.TryNumber(delegate { return transition.AdvanceTime; }, out advanceTime)
                           ? Units.FormatPlain(advanceTime) : string.Empty;
            // THE ROW LABELS ARE PAINTED BY THE SECTION, from each control's Enabled
            // flag, so a strip that has just gone live leaves its label gray until
            // something else happens to repaint. Measured on the From row: pressing Push
            // lit the four buttons and the word beside them stayed dim.
            Invalidate();
            _after.SetEnabled(timed);
        }

        /// <summary>
        /// Which of the five buttons a transition number belongs to. Morph is matched as a
        /// RANGE because its three flavours -- by object, by word, by character -- are
        /// three numbers, and a deck somebody set up by hand may hold any of them.
        /// </summary>
        private static int IndexOf(int effect)
        {
            if (effect == Motion.TransitionNone) return EffectNone;
            if (Motion.IsMorph(effect)) return EffectMorph;
            if (effect == Motion.TransitionFade) return EffectFade;
            if (Motion.IsPush(effect)) return EffectPush;
            if (Motion.IsWipe(effect)) return EffectWipe;
            return -1;          // something from the other 149, left alone and not claimed
        }

        private void SetEnabled(bool on)
        {
            _effects.Enabled = on;
            _from.Enabled = on && _from.SelectedIndex >= 0;
            _duration.SetEnabled(on);
            _advance.Enabled = on;
            _after.SetEnabled(on && _advance.IsOn(AfterItem));
        }

        private void SetEffect(int index)
        {
            Motion.From edge = _from.SelectedIndex >= 0
                               ? (Motion.From)_from.SelectedIndex : Motion.From.Bottom;
            int effect;
            switch (index)
            {
                case EffectNone: effect = Motion.TransitionNone; break;
                case EffectMorph: effect = Motion.TransitionMorph; break;
                case EffectFade: effect = Motion.TransitionFade; break;
                case EffectPush: effect = Motion.PushFrom(edge); break;
                default: effect = Motion.WipeFrom(edge); break;
            }
            Apply(effect);
        }

        private void SetFrom(int index)
        {
            int current = Current();
            var edge = (Motion.From)index;
            if (Motion.IsPush(current)) Apply(Motion.PushFrom(edge));
            else if (Motion.IsWipe(current)) Apply(Motion.WipeFrom(edge));
        }

        private int Current()
        {
            if (_context.Slide == null) return Motion.TransitionNone;
            int effect;
            return Om.TryInt(delegate { return _context.Slide.SlideShowTransition.EntryEffect; },
                             out effect) ? effect : Motion.TransitionNone;
        }

        /// <summary>
        /// Writes the transition. NOTE THE CLEAR FIRST: this is how
        /// <see cref="VideoSegments.Ppt.ApplyFadeTransition"/> has always done it, because
        /// setting one effect straight over another does not always take.
        /// </summary>
        private void Apply(int effect)
        {
            if (_context.Slide == null) return;
            try
            {
                _writing = true;
                dynamic transition = _context.Slide.SlideShowTransition;
                transition.EntryEffect = Motion.TransitionNone;
                if (effect != Motion.TransitionNone) transition.EntryEffect = effect;
            }
            catch (Exception ex) { Log.Error("writing the transition", ex); }
            finally { _writing = false; Read(_context); }
        }

        private void SetDuration()
        {
            double seconds;
            if (!Units.TryParsePlain(_duration.Value, out seconds) || seconds <= 0)
            { _duration.Revert(); return; }
            Write(delegate (dynamic t) { t.Duration = (float)seconds; });
        }

        private void SetAdvance(int index)
        {
            bool on = _advance.IsOn(index);
            if (index == OnClickItem)
                Write(delegate (dynamic t) { t.AdvanceOnClick = on ? Motion.MsoTrue : Motion.MsoFalse; });
            else
                Write(delegate (dynamic t) { t.AdvanceOnTime = on ? Motion.MsoTrue : Motion.MsoFalse; });
        }

        private void SetAfterTime()
        {
            double seconds;
            if (!Units.TryParsePlain(_after.Value, out seconds) || seconds < 0)
            { _after.Revert(); return; }
            Write(delegate (dynamic t) { t.AdvanceTime = (float)seconds; });
        }

        private void Write(Action<dynamic> change)
        {
            if (_context.Slide == null) return;
            try
            {
                _writing = true;
                change(_context.Slide.SlideShowTransition);
            }
            catch (Exception ex) { Log.Error("writing the transition", ex); }
            finally { _writing = false; Read(_context); }
        }
    }
}
