using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using Microsoft.Win32;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Copy one shape, then put chosen parts of it on others.
    ///
    /// PowerPoint has a format painter, and it carries exactly one thing: formatting. It
    /// cannot match two shapes to the same SIZE, cannot put one where another was, and
    /// cannot copy the yellow adjustment handle that says how round a rounded rectangle
    /// is -- which is the one people most often want, because matching a corner radius by
    /// eye is impossible and there is no number for it anywhere in the UI.
    ///
    /// So the copy is a snapshot of five separable things and the paste writes whichever
    /// of them are ticked. Format is still PowerPoint's own PickUp and Apply underneath,
    /// because re-implementing "all formatting" would be a worse version of something
    /// that already works.
    ///
    /// AT THE TOP OF THE PANE on purpose. It applies to every shape there is, where Text,
    /// Fill and Line each apply to some of them, and a tool that comes and goes depending
    /// on what is selected is one you stop reaching for.
    /// </summary>
    internal class PainterSection : LabeledSection
    {
        private const string SettingsKey = @"Software\PowerPanes\Panes";

        private readonly IconStrip _painter;
        private readonly IconStrip _extra;
        private readonly TogglePill _size;
        private readonly TogglePill _position;
        private readonly TogglePill _format;
        private readonly TogglePill _adjust;
        private readonly TogglePill _animation;
        private readonly TogglePill _name;

        /// <summary>
        /// The painter the keyboard shortcuts talk to.
        ///
        /// There is one Format pane per document window, so "which painter" is a real
        /// question, and the honest answer is the one PowerPoint last refreshed -- which
        /// is the one on the window the owner is looking at. Set from Read, which only
        /// runs for a pane that is actually on screen.
        /// </summary>
        internal static PainterSection Current;

        private ShapeContext _context = ShapeContext.Empty();
        private Snapshot _held;

        /// <summary>
        /// Paste left switched on by a double-click, so a copy can be put on one shape
        /// after another without coming back here between them. PowerPoint's own format
        /// painter works this way and nobody discovers it, which is reason enough to
        /// make the button look different while it is on.
        /// </summary>
        private bool _sticky;

        /// <summary>
        /// The selection the sticky paste has already been applied to. Read runs on a
        /// timer, so without this it would paste onto the same shape forever.
        /// </summary>
        private string _pastedOn;

        internal PainterSection(PaneTheme theme) : base(theme)
        {
            // ALL FOUR TOOLS IN ONE ROW ACROSS THE TOP, THE TICKS UNDERNEATH.
            //
            // The owner, 2026-12-04, reversing his own layout of the day before: "can we go
            // back to the layout where all 4 buttons were up top and the toggles were
            // below?"
            //
            // WHAT THE TALL PAIR BOUGHT, AND WHAT IT COST. It bought a sentence -- the six
            // ticks are the CARGO PowerPick and PowerPaint carry, not settings for the
            // pane -- and the sentence survives this layout anyway, because the ticks are
            // now directly UNDER the buttons instead of beside them. What it cost was
            // width: the six pills had to fit in whatever was left of the row beside a
            // 36px button, and at the 285px the owner settled on, that is exactly what
            // cropped "Format" and swallowed "Name". A RowStack lays its children out left
            // to right at fixed widths and lets the last one run off the end, so a row
            // short of its PreferredWidth loses its TAIL -- which is why the damage was to
            // the last pill of each row and nothing else.
            //
            // 150% OF AN ORDINARY CELL (owner: "make them 150% of the size of the rest of
            // the icons since they will be very popular tools to use"). An ordinary strip
            // cell in this pane is 22 logical pixels; these are 33.
            //
            // AND THE GLYPHS HAD TO BE REDRAWN FOR IT. A mark built from hard-coded pixel
            // sizes does not grow with its cell, it gets thinner -- the old PowerPick drew
            // a bar 4.5 pixels tall, which is a 3:1 plinth in a 22px cell and a 9:1
            // pinstripe in a 33px one. All four were redrawn from the owner's mockups on
            // 2026-12-04 in fractions of their box, which is what makes a bigger cell a
            // bigger drawing rather than a stretched one.
            _painter = new IconStrip(theme)
            {
                ShowsSelection = false,
                Cell = BigCell,
                Gap = BigGap,
                Framed = true
            };
            _painter.SetItems(Tip,
                Icon.PickUpTool, Tips.Write(Tips.Keyed("PowerPick", "Ctrl+Shift+C"),
                    "Remembers the selected shape: its formatting, its size, where it is,"
                    + " its adjustment handles, and its animation.",
                    "What comes back out is whichever of the six ticks beside it are on,"
                    + " so one copy serves several different pastes."),
                Icon.PaintTool, Tips.Write(Tips.Keyed("PowerPaint", "Ctrl+Shift+V"),
                    "Puts the ticked parts of the remembered shape on everything selected"
                    + " now.",
                    "DOUBLE-CLICK to leave it on: then click a shape and it is painted,"
                    + " one after another, until you press Escape or click Paint again.",
                    "The copy is kept until you take another one.",
                    "Ctrl+Shift+C and Ctrl+Shift+V were PowerPoint's own format painter."
                    + " They now carry size, position, adjustments, and animation too."));
            _painter.Picked += delegate (IconStrip strip, int index)
            {
                if (index == CopyItem) { Copy(); return; }

                // A second click on an already-sticky Paste turns it off, which is the
                // obvious way out and does not depend on noticing the Escape key.
                if (_sticky) { StopSticky(); return; }
                Paste();
            };
            _painter.PickedTwice += delegate (IconStrip strip, int index)
            {
                if (index != PasteItem || _held == null) return;
                _sticky = true;
                _pastedOn = Signature(_context);
                _painter.ArmedIndex = PasteItem;
                Paste();
            };

            // The same size and the same gap as the pair beside it, so the four read as
            // one row of four rather than as two plus two. They stay two STRIPS because
            // they are two different kinds of thing underneath -- PowerPick arms PowerPaint
            // and can hold it lit, while PowerPaste and PowerSwap are one-shot commands --
            // and because every index in this file is an index into one of them.
            _extra = new IconStrip(theme)
            {
                ShowsSelection = false,
                Cell = BigCell,
                Gap = BigGap,
                Framed = true
            };
            _extra.SetItems(Tip,
                Icon.PasteInPlace, Tips.Write(Tips.Keyed("PowerPaste", "Ctrl+Shift+Alt+V"),
                    "Pastes the clipboard where it was CUT OR COPIED FROM, instead of"
                    + " nudged down and to the right.",
                    "PowerPoint offsets a paste by 12 points whenever the slide already"
                    + " holds the same thing, and again for every further paste -- 12,"
                    + " then 24, then 36. This puts it back.",
                    "If nothing on the slide matches what was pasted, PowerPoint had"
                    + " nothing to offset from and the paste is left where it landed."),
                Icon.SwapObjects, Tips.Write("PowerSwap",
                    "Exchanges two shapes: each takes the other's position AND size, so"
                    + " they trade places exactly.",
                    "Select exactly two. With any other number it is grayed out.",
                    "It ignores the six ticks above. Those say what PowerPaint carries;"
                    + " a swap is always the geometry, or the button would do nothing"
                    + " at all with the default ticks."));
            _extra.Picked += delegate (IconStrip strip, int index)
            {
                if (index == PasteInPlaceItem) PasteInPlace(); else Swap();
            };

            _size = NewPill("Size", Tips.Write("Size",
                "Makes the shapes the same width and height as the one copied."));
            _position = NewPill("Position", Tips.Write("Position",
                "Moves the shapes to where the copied one is.",
                "Useful for stacking: copy one, then put the rest exactly on top of it."));
            _format = NewPill("Format", Tips.Write("Format",
                "Fill, line, effects, and text formatting -- what PowerPoint's own format"
                + " painter carries."));
            _adjust = NewPill("Adjustments", Tips.Write("Adjustments",
                "The yellow handles: corner radius, arrow head size, callout tail, and the"
                + " rest.",
                "Only where the shapes have the SAME handles, which in practice means the"
                + " same kind of shape. A rectangle has none to take."));
            _animation = NewPill("Animation", Tips.Write("Animation",
                "The animation effects on the copied shape, with their timings.",
                "Entrance and emphasis effects transfer. An EXIT effect cannot be"
                + " recreated -- PowerPoint exposes no way to say an effect is an exit"
                + " one -- so those are skipped rather than quietly turned into"
                + " entrances."));

            // THE MORPH TRICK IS WHY THIS EXISTS. The owner, 2026-12-03: "especially
            // useful when you want to make sure one object morphs into another on another
            // slide with the !!... trick". Morph pairs shapes by NAME when both start with
            // "!!", and typing the same name twice by hand into the PowerLayers pane is
            // exactly the kind of thing that is wrong by one character.
            // NAMED "Name", not "Object name" -- the owner shortened it on 2026-12-03,
            // the day after it was added. Worth the two words: this row is the one that
            // decides how wide the whole pane has to be, and the tall buttons beside it
            // now take room the pills used to have.
            _name = NewPill("Name", Tips.Write("Object name",
                "Gives the shapes the same name as the one copied -- the name shown in the"
                + " PowerLayers pane.",
                "This is how Morph is told that two shapes are the same object: name both"
                + " of them starting with !! and Morph will tween between them across"
                + " slides however different they look.",
                "Paste onto SEVERAL shapes and they all take that one name, which is"
                + " deliberate here and confusing anywhere else. Off by default for that"
                + " reason."));

            // NO SPACER ON EITHER ROW. Three pills nearly fill the room left beside the
            // tall buttons, and RowStack counts a stretchy child as 60px when it reports
            // how wide the row needs to be -- which would have made this section ask for a
            // pane 66px wider than it needs for nothing. With nothing stretchy the pills
            // simply sit left, which is where the spacer was putting them anyway.
            var first = new RowStack(theme);
            first.Add(_size, 46);
            first.Add(_position, 64);
            first.Add(_format, 58);

            var second = new RowStack(theme);
            second.Add(_adjust, 86);
            second.Add(_animation, 74);
            second.Add(_name, 46);

            var tools = new RowStack(theme);
            tools.Add(_painter, _painter.PreferredLength);
            tools.Add(_extra, _extra.PreferredLength);
            AddRow(null, tools, Theme.S(BigCell));

            AddRow(null, first);
            AddRow(null, second);
        }

        private TogglePill NewPill(string text, string tip)
        {
            var pill = new TogglePill(Theme, text);
            // Format and Adjustments on by default: between them they are what "make this
            // one look like that one" means, and Adjustments is the part PowerPoint has
            // never offered.
            pill.Checked = Remembered(text, text == "Format" || text == "Adjustments");
            pill.Toggled += delegate { Remember(text, pill.Checked); };
            Tip.SetToolTip(pill, tip);
            return pill;
        }

        // ---------------- IFormatSection ----------------

        /// <summary>
        /// Always. Every other section comes and goes with what is selected, and a tool
        /// that moves around the pane is one you stop finding.
        /// </summary>
        public override bool AppliesTo(ShapeContext context) { return true; }

        public override void Read(ShapeContext context)
        {
            _context = context;
            Current = this;
            // THE STRIP STAYS ON AND THE ITEMS DECIDE FOR THEMSELVES. It used to be
            // switched off wholesale when nothing was selected, which was right while
            // every button here needed a shape -- PowerPaste does not. It is a
            // clipboard action and is the one button that works with nothing picked.
            _painter.Enabled = true;
            _painter.SetItemEnabled(CopyItem, context.HasSelection);
            _painter.SetItemEnabled(PasteItem, context.HasSelection && _held != null);
            _extra.Enabled = true;
            _extra.SetItemEnabled(PasteInPlaceItem, true);

            // Swap needs a pair. Said in the UI rather than discovered by clicking.
            _extra.SetItemEnabled(SwapItem, context.HasSelection && context.Count == 2);

            if (!_sticky) return;

            // Escape clears the selection, and that is how leaving sticky paste is
            // noticed: PowerPoint gives an add-in no key events of its own.
            if (!context.HasSelection) { StopSticky(); return; }

            string now = Signature(context);
            if (now == _pastedOn) return;
            _pastedOn = now;
            Paste();
        }

        /// <summary>Ctrl+Shift+C. Flashes the button so the shortcut looks like a press.</summary>
        internal void CopyFromShortcut()
        {
            Log.Write("Ctrl+Shift+C: selection=" + _context.HasSelection);
            if (!_context.HasSelection) return;
            _painter.Flash(CopyItem);
            Copy();
        }

        /// <summary>
        /// Ctrl+Shift+Alt+V. Unlike the other two this needs nothing selected, so there
        /// is no guard here beyond having a pane to send it to.
        /// </summary>
        internal void PasteInPlaceFromShortcut()
        {
            Log.Write("Ctrl+Shift+Alt+V: PowerPaste");
            _extra.Flash(PasteInPlaceItem);
            PasteInPlace();
        }

        /// <summary>Ctrl+Shift+V.</summary>
        internal void PasteFromShortcut()
        {
            Log.Write("Ctrl+Shift+V: selection=" + _context.HasSelection
                      + " held=" + (_held != null));
            if (!_context.HasSelection || _held == null) return;
            _painter.Flash(PasteItem);
            Paste();
        }

        /// <summary>The strip reads Pick Up, Paint, PowerPaste, PowerSwap.</summary>
        // TWO STRIPS, SO TWO SETS OF INDEXES, AND THEY BOTH START AT ZERO. Named rather
        // than written as numbers because moving PowerPaste and PowerSwap out of the main
        // strip changed two of these and left the other two alone -- the shape of mistake
        // that put Freeform's branch on Rectangle in ShapesSection last week.
        /// <summary>
        /// The cell the four tools are drawn in, logical: 150% of this pane's ordinary 22.
        /// </summary>
        private const int BigCell = 33;

        /// <summary>
        /// The air between them, and it is deliberately the SAME number inside a strip and
        /// between the two strips. RowStack puts 6 between its children, so anything else
        /// here would make the seam in the middle of the row of four wider or narrower than
        /// the other two gaps -- which is a picture of the implementation rather than of
        /// what the buttons do.
        /// </summary>
        private const int BigGap = 6;

        private const int CopyItem = 0;            // _painter
        private const int PasteItem = 1;           // _painter
        private const int PasteInPlaceItem = 0;    // _extra
        private const int SwapItem = 1;            // _extra

        /// <summary>
        /// How far PowerPoint nudges a paste, in points, and how many nudges to look
        /// back through. MEASURED, twice: a shape at 0,0 pasted onto a slide that
        /// already holds it lands at 12,12, and pasting again gives 24,24 then 36,36 --
        /// the offset ACCUMULATES, so subtracting 12 once is not the fix.
        /// </summary>
        private const double PasteNudge = 12;
        private const double MaxNudges = 20;

        /// <summary>
        /// Pastes, then puts the copy back where the thing it was copied from sits.
        ///
        /// WHAT POWERPOINT ACTUALLY DOES, measured rather than assumed. It does not
        /// always offset a paste: it offsets when the target slide ALREADY HOLDS the
        /// thing being pasted. Paste onto a slide with nothing like it and the copy
        /// lands exactly in place with no help needed. That is why the same action
        /// seems to misbehave only sometimes -- it depends on the slide, not the paste.
        ///
        /// So the original is found rather than remembered: a shape on the slide, the
        /// same size as the copy, sitting exactly up and left of it by an EQUAL amount
        /// that is a whole number of 12-point nudges. Nothing else on a slide lands on
        /// that diagonal by accident, and a shape the owner deliberately placed 100
        /// points away is not a multiple of 12 and is left alone.
        ///
        /// A NAME MATCH WINS over a size-only match. A full-screen video and the media
        /// placeholder behind it are the same size and both sit at 0,0, so size alone
        /// is ambiguous -- here it happens not to matter because both give the same
        /// answer, but that is luck and not a rule.
        /// </summary>
        private void PasteInPlace()
        {
            dynamic slide;
            try { slide = _context.Application.ActiveWindow.View.Slide; }
            catch (Exception ex) { Log.Error("finding the slide to paste onto", ex); return; }

            dynamic pasted;
            try { pasted = slide.Shapes.Paste(); }
            catch (Exception ex) { Log.Error("pasting", ex); return; }

            int count;
            try { count = Convert.ToInt32(pasted.Count); }
            catch { Log.Write("PowerPaste: nothing was pasted"); return; }
            if (count == 0) { Log.Write("PowerPaste: the clipboard held nothing to paste"); return; }

            // Z ORDER IS THE IDENTITY HERE, not the name. A paste keeps the name, so the
            // slide now holds two shapes called the same thing and a name cannot tell
            // the copy from what it was copied from. ZOrderPosition is unique.
            var fresh = new HashSet<int>();
            for (int i = 1; i <= count; i++)
                try { fresh.Add(Convert.ToInt32(pasted.Item(i).ZOrderPosition)); }
                catch { }

            int moved = 0;
            for (int i = 1; i <= count; i++)
            {
                try { if (PutBack(slide, pasted.Item(i), fresh)) moved++; }
                catch (Exception ex) { Log.Error("putting a pasted shape back", ex); }
            }

            Log.Write("PowerPaste: pasted " + count + ", put " + moved + " back in place");
        }

        /// <summary>Moves one pasted shape onto the shape it was offset from. True if it moved.</summary>
        private static bool PutBack(dynamic slide, dynamic copy, HashSet<int> fresh)
        {
            double left = Convert.ToDouble(copy.Left), top = Convert.ToDouble(copy.Top);
            double wide = Convert.ToDouble(copy.Width), tall = Convert.ToDouble(copy.Height);
            string name = null;
            try { name = (string)copy.Name; } catch { }

            double bestLeft = 0, bestTop = 0, bestStep = -1;
            bool bestNamed = false;

            int n = Convert.ToInt32(slide.Shapes.Count);
            for (int i = 1; i <= n; i++)
            {
                dynamic other;
                try { other = slide.Shapes.Item(i); } catch { continue; }
                try { if (fresh.Contains(Convert.ToInt32(other.ZOrderPosition))) continue; }
                catch { continue; }

                double ow, oh, ol, ot;
                try
                {
                    ow = Convert.ToDouble(other.Width); oh = Convert.ToDouble(other.Height);
                    ol = Convert.ToDouble(other.Left); ot = Convert.ToDouble(other.Top);
                }
                catch { continue; }

                if (Math.Abs(ow - wide) > 0.5 || Math.Abs(oh - tall) > 0.5) continue;

                double dx = left - ol, dy = top - ot;
                if (Math.Abs(dx - dy) > 0.5) continue;          // must be on the diagonal
                if (dx < PasteNudge - 0.5) continue;            // must be down and right of it
                if (dx > PasteNudge * MaxNudges + 0.5) continue;

                double steps = dx / PasteNudge;
                if (Math.Abs(steps - Math.Round(steps)) > 0.05) continue;  // whole nudges only

                bool named = name != null && NameMatches(other, name);

                // A name match beats any size-only match; among equals, the one FURTHEST
                // up-left, which is the one the copies have been marching away from.
                if (bestStep < 0 || (named && !bestNamed) || (named == bestNamed && dx > bestStep))
                {
                    bestStep = dx; bestLeft = ol; bestTop = ot; bestNamed = named;
                }
            }

            if (bestStep < 0) return false;
            copy.Left = (float)bestLeft;
            copy.Top = (float)bestTop;
            return true;
        }

        private static bool NameMatches(dynamic shape, string name)
        {
            try { return string.Equals((string)shape.Name, name, StringComparison.Ordinal); }
            catch { return false; }
        }

        /// <summary>
        /// Exchanges two shapes, so each ends up in the other's rectangle.
        ///
        /// POSITION AND SIZE BOTH, which is what makes it a swap rather than two moves:
        /// each shape ends up occupying exactly the rectangle the other had, and doing
        /// it twice puts everything back.
        ///
        /// IT IGNORES THE FIVE TICKS. They say what PAINT carries, and their defaults
        /// are Format and Adjustments -- so a swap that honoured them would, out of the
        /// box, exchange formatting and leave the shapes where they were. A button
        /// called Swap that does not move anything is worse than one with no options.
        ///
        /// LockAspectRatio HAS TO COME OFF FIRST. With it on, writing Width drags Height
        /// after it, so a picture lands at neither its own size nor the other's -- and
        /// the shape it was swapped with is then measured against a size that no longer
        /// exists. Both are read before anything is written, and both are put back in a
        /// finally.
        /// </summary>
        private void Swap()
        {
            if (_context == null || !_context.HasSelection || _context.Count != 2)
            {
                Log.Write("PowerSwap: needs exactly two shapes, got "
                          + (_context == null ? 0 : _context.Count));
                return;
            }

            dynamic a = null, b = null;
            object aLock = null, bLock = null;
            try
            {
                a = _context.Range.Item(1);
                b = _context.Range.Item(2);

                if (IsLocked(a) || IsLocked(b))
                {
                    // Locked blocks the WRITE, not the read, and the write fails with
                    // "The specified value is out of range" -- which says nothing about
                    // locking to anybody reading the log.
                    Log.Write("PowerSwap: one of the two shapes is locked, so it cannot move");
                    return;
                }

                float aLeft = Convert.ToSingle(a.Left), aTop = Convert.ToSingle(a.Top);
                float aWide = Convert.ToSingle(a.Width), aTall = Convert.ToSingle(a.Height);
                float bLeft = Convert.ToSingle(b.Left), bTop = Convert.ToSingle(b.Top);
                float bWide = Convert.ToSingle(b.Width), bTall = Convert.ToSingle(b.Height);

                aLock = Unlock(a);
                bLock = Unlock(b);

                a.Width = bWide; a.Height = bTall; a.Left = bLeft; a.Top = bTop;
                b.Width = aWide; b.Height = aTall; b.Left = aLeft; b.Top = aTop;

                _extra.Flash(SwapItem);
                Log.Write(string.Format("PowerSwap: {0} and {1} traded places", ShapeName(a), ShapeName(b)));
            }
            catch (Exception ex) { Log.Error("swapping two shapes", ex); }
            finally
            {
                Relock(a, aLock);
                Relock(b, bLock);
            }
        }

        private static bool IsLocked(dynamic shape)
        {
            try { return Convert.ToInt32(shape.Locked) != 0; }
            catch { return false; }
        }

        private static string ShapeName(dynamic shape)
        {
            try { return (string)shape.Name; }
            catch { return "?"; }
        }

        /// <summary>Turns the aspect lock off, answering what it was so it can go back.</summary>
        private static object Unlock(dynamic shape)
        {
            try
            {
                object was = shape.LockAspectRatio;
                shape.LockAspectRatio = 0;
                return was;
            }
            catch { return null; }
        }

        private static void Relock(dynamic shape, object was)
        {
            if (shape == null || was == null) return;
            try { shape.LockAspectRatio = was; }
            catch (Exception ex) { Log.Error("restoring the aspect lock", ex); }
        }

        private void StopSticky()
        {
            _sticky = false;
            _pastedOn = null;
            _painter.ArmedIndex = -1;
        }

        /// <summary>
        /// Enough of the selection to notice it changing. Names are unique on a slide,
        /// so the first one plus the count tells one selection from the next.
        /// </summary>
        private static string Signature(ShapeContext context)
        {
            if (context == null || !context.HasSelection) return "none";
            try { return context.Count + ":" + context.Range.Item(1).Name; }
            catch { return context.Count + ":?"; }
        }

        // ---------------- the snapshot ----------------

        private class EffectInfo
        {
            internal int Type;
            internal int Trigger;
            internal float Duration;
            internal float Delay;
            internal float Repeat;
        }

        private class Snapshot
        {
            internal float Width, Height, Left, Top;
            internal string Name;
            internal double[] Adjustments;
            internal List<EffectInfo> Effects;
        }

        private void Copy()
        {
            if (_context.First == null) return;
            var held = new Snapshot();
            dynamic shape = _context.First;

            try
            {
                // PickUp is PowerPoint's own, and it keeps its copy in PowerPoint rather
                // than here -- so Format needs nothing stored on this side.
                shape.PickUp();
            }
            catch (Exception ex) { Log.Error("copying the formatting", ex); }

            try
            {
                held.Width = (float)shape.Width;
                held.Height = (float)shape.Height;
                held.Left = (float)shape.Left;
                held.Top = (float)shape.Top;
            }
            catch (Exception ex) { Log.Error("copying the size and position", ex); }

            try { held.Name = (string)shape.Name; }
            catch (Exception ex) { Log.Error("copying the object name", ex); }

            held.Adjustments = ReadAdjustments(shape);
            held.Effects = ReadEffects(shape);
            _held = held;
            Log.Write("painter: copied " + Describe(held));
        }

        private static string Describe(Snapshot held)
        {
            return string.Format("{0}x{1} at {2},{3}, {4} adjustment(s), {5} effect(s)",
                held.Width, held.Height, held.Left, held.Top,
                held.Adjustments == null ? 0 : held.Adjustments.Length,
                held.Effects == null ? 0 : held.Effects.Count);
        }

        private static double[] ReadAdjustments(dynamic shape)
        {
            try
            {
                dynamic all = shape.Adjustments;
                int count = (int)all.Count;
                var values = new double[count];
                for (int i = 1; i <= count; i++) values[i - 1] = (double)(float)all.Item(i);
                return values;
            }
            catch (Exception ex) { Log.Error("reading the adjustments", ex); return new double[0]; }
        }

        /// <summary>
        /// The animation effects on one shape, as plain numbers.
        ///
        /// An Effect cannot be copied as an object: there is no Clone, and the only way to
        /// make one is AddEffect, which takes a type and a trigger. Effect.Exit is
        /// READ-ONLY, so an exit effect cannot be recreated at all -- it is left out here
        /// rather than silently added back as an entrance, which is what it would become.
        /// </summary>
        private static List<EffectInfo> ReadEffects(dynamic shape)
        {
            var found = new List<EffectInfo>();
            try
            {
                dynamic sequence = shape.Parent.TimeLine.MainSequence;
                int count = (int)sequence.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic effect = sequence.Item(i);
                    if (!ReferenceEquals(effect.Shape, shape) && (string)effect.Shape.Name != (string)shape.Name)
                        continue;
                    double exit;
                    if (Om.TryNumber(delegate { return effect.Exit; }, out exit) && exit != 0) continue;

                    dynamic timing = effect.Timing;
                    found.Add(new EffectInfo
                    {
                        Type = (int)effect.EffectType,
                        Trigger = (int)timing.TriggerType,
                        Duration = (float)timing.Duration,
                        Delay = (float)timing.TriggerDelayTime,
                        Repeat = (float)timing.RepeatCount
                    });
                }
            }
            catch (Exception ex) { Log.Error("reading the animation", ex); }
            return found;
        }

        // ---------------- the paste ----------------

        private void Paste()
        {
            if (_held == null || _context.Range == null) return;

            if (_format.Checked)
                try { _context.Range.Apply(); }
                catch (Exception ex) { Log.Error("pasting the formatting", ex); }

            for (int i = 1; i <= _context.Count; i++)
            {
                dynamic shape;
                try { shape = _context.Range.Item(i); }
                catch (Exception ex) { Log.Error("reaching a selected shape", ex); continue; }

                if (_size.Checked)
                    try { shape.Width = _held.Width; shape.Height = _held.Height; }
                    catch (Exception ex) { Log.Error("pasting the size", ex); }

                if (_position.Checked)
                    try { shape.Left = _held.Left; shape.Top = _held.Top; }
                    catch (Exception ex) { Log.Error("pasting the position", ex); }

                // NAME BEFORE THE REST WOULD BE WRONG-HEADED AND AFTER IT IS FINE: nothing
                // else here addresses the shape by name, so the order does not matter --
                // but an empty name does. PowerPoint accepts "" and then the shape has no
                // handle in the PowerLayers pane at all, so a copy that failed to read a
                // name must not be pasted as one.
                if (_name.Checked && !string.IsNullOrEmpty(_held.Name))
                    try { shape.Name = _held.Name; }
                    catch (Exception ex) { Log.Error("pasting the object name", ex); }

                if (_adjust.Checked) PasteAdjustments(shape);
                if (_animation.Checked) PasteEffects(shape);
            }
        }

        /// <summary>
        /// Adjustment handles only transfer between shapes that HAVE the same handles.
        ///
        /// They are an unnamed list of numbers whose meaning depends entirely on the shape
        /// -- adjustment 1 on a rounded rectangle is its corner radius and on a callout is
        /// the tail. Writing one list into a different kind of shape produces a shape
        /// nobody asked for, so a count that does not match is left alone.
        /// </summary>
        private void PasteAdjustments(dynamic shape)
        {
            if (_held.Adjustments == null || _held.Adjustments.Length == 0) return;
            try
            {
                object all = shape.Adjustments;
                int count = Convert.ToInt32(all.GetType().InvokeMember(
                    "Count", System.Reflection.BindingFlags.GetProperty, null, all, null));
                if (count != _held.Adjustments.Length) return;

                // THROUGH REFLECTION, NOT THE dynamic INDEXER. Adjustments.Item is a
                // parameterized default property, and `all[i + 1] = value` on a dynamic
                // COM object binds without error and WRITES NOTHING -- measured: a
                // rounded rectangle copied at 0.35 and pasted onto one at 0.05 stayed at
                // 0.05, with no exception and nothing in the log. A silent no-op is the
                // worst shape a bug can take, so this asks for the property put by name.
                for (int i = 0; i < _held.Adjustments.Length; i++)
                    all.GetType().InvokeMember("Item",
                        System.Reflection.BindingFlags.SetProperty, null, all,
                        new object[] { i + 1, (float)_held.Adjustments[i] });
            }
            catch (Exception ex) { Log.Error("pasting the adjustments", ex); }
        }

        private void PasteEffects(dynamic shape)
        {
            if (_held.Effects == null) return;
            try
            {
                dynamic sequence = shape.Parent.TimeLine.MainSequence;

                // Replace rather than add. Pasting onto a shape that already has effects
                // would otherwise pile one set on top of another, and the second paste
                // would differ from the first -- which is not what a painter does.
                for (int i = (int)sequence.Count; i >= 1; i--)
                {
                    dynamic effect = sequence.Item(i);
                    if ((string)effect.Shape.Name == (string)shape.Name) effect.Delete();
                }

                foreach (EffectInfo info in _held.Effects)
                {
                    dynamic added = sequence.AddEffect(shape, info.Type, 0, info.Trigger);
                    dynamic timing = added.Timing;
                    timing.Duration = info.Duration;
                    timing.TriggerDelayTime = info.Delay;
                    if (info.Repeat > 0) timing.RepeatCount = info.Repeat;
                }
            }
            catch (Exception ex) { Log.Error("pasting the animation", ex); }
        }

        // ---------------- remembering the ticks ----------------

        private static bool Remembered(string name, bool fallback)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(SettingsKey))
                {
                    if (key == null) return fallback;
                    object value = key.GetValue("Paint." + name);
                    return value == null ? fallback : Convert.ToInt32(value) != 0;
                }
            }
            catch (Exception ex) { Log.Error("reading the painter settings", ex); return fallback; }
        }

        private static void Remember(string name, bool on)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(SettingsKey))
                    if (key != null) key.SetValue("Paint." + name, on ? 1 : 0, RegistryValueKind.DWord);
            }
            catch (Exception ex) { Log.Error("remembering the painter settings", ex); }
        }
    }

    /// <summary>
    /// A word you can switch on and off.
    ///
    /// The five things the painter can carry need NAMES. A drawn glyph for "Adjustments"
    /// would be a puzzle, and five puzzles in a row is a pane nobody reads -- so these
    /// are the one place in the pane where a control is a word rather than a picture.
    /// </summary>
    internal class TogglePill : Control
    {
        private PaneTheme _theme;
        private bool _checked;
        private bool _hot;

        internal event Action<TogglePill> Toggled;

        internal TogglePill(PaneTheme theme, string text)
        {
            _theme = theme;
            Text = text;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint
                     | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            Font = new Font("Segoe UI", 8.5f);
            Size = new Size(60, 20);
            TabStop = false;
            Cursor = Cursors.Hand;
        }

        internal bool Checked
        {
            get { return _checked; }
            set { if (_checked == value) return; _checked = value; Invalidate(); }
        }

        internal void ApplyTheme(PaneTheme theme) { _theme = theme; Invalidate(); }

        protected override void OnMouseEnter(EventArgs e) { _hot = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hot = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnClick(EventArgs e)
        {
            base.OnClick(e);
            _checked = !_checked;
            Invalidate();
            var handler = Toggled;
            if (handler != null) handler(this);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(_theme.Background);

            var box = new RectangleF(0.5f, 1.5f, Width - 1.5f, Height - 3f);
            Color edge = _checked ? _theme.Accent : (_hot ? _theme.FieldBorderHot : _theme.FieldBorder);

            using (var path = Rounded(box, 3f))
            {
                if (_checked || _hot)
                    using (var fill = new SolidBrush(_checked
                               ? GlyphButton.Blend(_theme.Accent, _theme.Background, 0.22f)
                               : GlyphButton.Blend(_theme.Text, _theme.Background, 0.08f)))
                        g.FillPath(fill, path);
                using (var pen = new Pen(edge)) g.DrawPath(pen, path);
            }

            TextRenderer.DrawText(g, Text, Font, new Rectangle(0, 0, Width, Height),
                _checked ? _theme.Text : _theme.Muted,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter
                | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        }

        private static GraphicsPath Rounded(RectangleF r, float radius)
        {
            float d = radius * 2f;
            var path = new GraphicsPath();
            path.AddArc(r.Left, r.Top, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Top, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.Left, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }
}
