using System;
using System.Collections.Generic;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// The handful of drawing tools that are worth a trip to the Insert tab, and the five
    /// boolean merges that are three clicks deep behind Shape Format.
    ///
    /// FREEFORM HAS NO idMso BUT IT DOES HAVE A LEGACY CONTROL ID. Every modern
    /// spelling is genuinely absent -- ShapeFreeform, ShapeCurve, ShapeScribble and a
    /// dozen variants all throw "value does not fall within the expected range" from
    /// GetEnabledMso. The OLD CommandBars control table still carries it, found by
    /// walking ids 1..12000 and reading each Caption:
    ///
    ///     1041  &amp;Curve             -- Enabled is FALSE, Execute throws E_FAIL
    ///      200  &amp;Freeform: Shape   -- Enabled, executes, arms the tool
    ///      409  Freeform: &amp;Scribble -- Enabled is FALSE
    ///
    /// So Freeform is armed through FindControl(msoControlButton, 200).Execute() and
    /// behaves exactly as the gallery item does. The general lesson: an idMso probe
    /// answering "absent" means absent FROM THE RIBBON, not absent.
    ///
    /// CURVE IS NOT HERE, and that is a decision rather than an oversight. It is
    /// unreachable by every route: its legacy control reports Enabled false and returns
    /// E_FAIL however it is called, and there is no gallery to fall back on --
    /// ShapesInsertGallery and ShapesMoreShapes both exist and both throw from
    /// ExecuteMso. Note the trap in that pair: an id can answer GetEnabledMso and still
    /// not be runnable, because a gallery is not a command. Measured 2026-11-27; the
    /// button was removed rather than left to do nothing, since Freeform covers the
    /// same ground -- click for straight edges, drag for freehand.
    ///
    /// The general lesson is the one already in this file for POST versus GET: an idMso
    /// probe answering "absent" means absent FROM THE RIBBON, not absent. And a probe
    /// that only asks whether an id EXISTS does not tell you it can be RUN --
    /// ShapesInsertGallery answers GetEnabledMso and throws from ExecuteMso, because a
    /// gallery is not a command.
    ///
    /// THE MERGES GO THROUGH THE RIBBON IDS, not ShapeRange.MergeShapes. That method
    /// takes an MsoMergeCmd and cannot be called late-bound from here at all: through
    /// dynamic it fails with "Could not convert argument 0", and through InvokeMember
    /// with a boxed int it fails with DISP_E_TYPEMISMATCH. ExecuteMso("ShapesUnion")
    /// acts on the current selection and was measured turning two shapes into one.
    /// </summary>
    internal class ShapesSection : LabeledSection
    {
        // MsoMergeCmd.
        private const int MergeUnion = 1, MergeCombine = 2, MergeFragment = 3,
                          MergeIntersect = 4, MergeSubtract = 5;

        private static readonly int[] MergeCommands =
            { MergeUnion, MergeCombine, MergeFragment, MergeIntersect, MergeSubtract };

        private static readonly string[] MergeIds =
            { "ShapesUnion", "ShapesCombine", "ShapesFragment", "ShapesIntersect", "ShapesSubtract" };

        // msoControlButton, and the legacy id found by walking the control table.
        private const int ControlButton = 1;
        private const int LegacyFreeform = 200;

        private readonly IconStrip _draw;
        private readonly IconStrip _merge;
        private readonly IconStrip _vector;

        private ShapeContext _context = ShapeContext.Empty();

        // What the selection looked like when a drawing tool was armed. The tool stays
        // lit until the selection changes, which is what happens the moment a shape is
        // drawn -- PowerPoint offers no event for "the tool was used".
        private string _armedWith;

        internal ShapesSection(PaneTheme theme) : base(theme)
        {
            _draw = new IconStrip(theme) { ShowsSelection = false, Cell = 26 };
            _draw.SetItems(Tip,
                Icon.ShapeLine, Tips.Write("Line",
                    "Arms the line tool: drag on the slide to draw one.",
                    "Hold Shift while you drag to keep it horizontal, vertical, or at 45."),
                Icon.ShapeOval, Tips.Write("Oval",
                    "Arms the oval tool: drag on the slide to draw one.",
                    "Hold Shift while you drag for a circle."),
                Icon.ShapeRounded, Tips.Write("Rounded rectangle",
                    "Arms the rounded rectangle tool.",
                    "Its corner radius is the yellow handle -- which the painter above can"
                    + " copy from one shape to another."),
                Icon.ShapeRect, Tips.Write("Rectangle",
                    "Arms the rectangle tool: drag on the slide to draw one.",
                    "Hold Shift while you drag for a square."),
                Icon.ShapeFreeform, Tips.Write("Freeform",
                    "Arms the freeform tool: click for straight edges, drag to draw"
                    + " freehand, and double-click to finish.",
                    "Close the shape by clicking back on the first point and it fills;"
                    + " finish anywhere else and it stays a line."),
                Icon.EditPoints, Tips.Write("Edit points",
                    "Shows the points of the selected shape so they can be dragged.",
                    "Only works on a freeform or a line; PowerPoint grays it out for"
                    + " anything else."),
                Icon.ShapeTextBox, Tips.Write("Text box",
                    "Arms the text box tool: drag on the slide to draw one, then type.",
                    "Drag a width and the box grows DOWNWARDS as you type; click without"
                    + " dragging and it grows sideways on one line instead."));
            _draw.Picked += delegate (IconStrip strip, int index) { StartDrawing(index); };
            AddRow(null, _draw, Theme.S(26));

            _merge = new IconStrip(theme) { ShowsSelection = false, Cell = 26 };
            _merge.SetItems(Tip,
                Icon.MergeUnion, Tips.Write("Union", "One shape covering everything selected."),
                Icon.MergeCombine, Tips.Write("Combine",
                    "Everything selected, with the overlaps cut OUT -- so the overlap"
                    + " becomes a hole."),
                Icon.MergeFragment, Tips.Write("Fragment",
                    "Every piece as its own shape, cut wherever the outlines cross."),
                Icon.MergeIntersect, Tips.Write("Intersect", "Only the part they all share."),
                Icon.MergeSubtract, Tips.Write("Subtract",
                    "The FIRST shape selected, less everything selected after it.",
                    "Order matters here and nowhere else in this row, so select the shape"
                    + " you are keeping first."));
            _merge.Picked += delegate (IconStrip strip, int index) { Merge(index); };

            // ITS OWN STRIP, BESIDE THE MERGES, not a sixth icon among them. The merge
            // strip is disabled below two shapes -- "a merge needs at least two" -- and
            // this is the one command in the row that wants exactly one. Sharing the
            // strip would mean it was grayed out in precisely the case it is for.
            _vector = new IconStrip(theme) { ShowsSelection = false, Cell = 26 };
            _vector.SetItems(Tip,
                Icon.TextToShape, Tips.Write("PowerTrace",
                    "Turns the text into a vector outline you can scale, recolor, and"
                    + " edit the points of. The text stops being text.",
                    "It REPLACES the shape. Duplicate it first if you want to keep the"
                    + " words editable.",
                    "The result is one shape with the aspect ratio locked, so dragging a"
                    + " corner cannot stretch the letters out of shape."));
            _vector.Picked += delegate { TextToShape(); };

            var row = new RowStack(theme);
            row.Add(_merge, _merge.PreferredLength);
            row.Add(_vector, _vector.PreferredLength);
            row.AddSpacer();
            AddRow(null, row, Theme.S(26));
        }

        /// <summary>
        /// Always. Drawing a shape is the one thing in this pane you do when NOTHING is
        /// selected, so a section that waited for a selection would never be there when
        /// it was wanted.
        /// </summary>
        public override bool AppliesTo(ShapeContext context) { return true; }

        public override void Read(ShapeContext context)
        {
            _context = context;

            // A drawn shape arrives selected, so the selection changing is the signal
            // that the armed tool was used. Escape also lands here, via the empty
            // selection it leaves behind.
            if (_armedWith != null && Signature(context) != _armedWith)
            {
                _armedWith = null;
                _draw.ArmedIndex = -1;
            }
            // A merge needs at least two shapes. PowerPoint allows one for some commands
            // and produces something surprising; requiring two is what the words on these
            // buttons mean.
            _merge.Enabled = context.HasSelection && context.Count > 1;

            // One shape that actually holds text. A group, a picture or an empty box has
            // nothing to trace.
            _vector.Enabled = context.HasSelection && context.HasTextFrame && !context.IsGroup;
        }

        // ---------------- drawing ----------------

        // THE TOOLS, BY NAME. These were positional literals until two were inserted into
        // the middle of the row on 2026-12-03 -- Rectangle after Rounded, Text Box after
        // Edit Points, both at the owner's request -- which silently moved Freeform's
        // legacy branch onto Rectangle and made Edit Points stay lit as though it were a
        // drawing tool. A row whose order is a design decision cannot have its order
        // written down as `index == 3` in another method.
        private const int DrawLine = 0;
        private const int DrawOval = 1;
        private const int DrawRounded = 2;
        private const int DrawRect = 3;
        private const int DrawFreeform = 4;
        private const int DrawEditPoints = 5;
        private const int DrawTextBox = 6;

        private void StartDrawing(int index)
        {
            bool armed;
            if (index == DrawFreeform) armed = RunLegacy(LegacyFreeform, "Freeform");
            else
            {
                // Each id was checked with GetEnabledMso against this build -- see Mso.cs
                // on why nothing here is written from memory. `ShapeRectangle` reports
                // "Rectangle" and `TextBoxInsert` reports "Text Box";
                // `TextBoxInsertGallery` is not an id at all.
                string id = index == DrawLine ? "ShapeStraightConnector"
                          : index == DrawOval ? "ShapeOval"
                          : index == DrawRounded ? "ShapeRoundedRectangle"
                          : index == DrawRect ? "ShapeRectangle"
                          : index == DrawTextBox ? "TextBoxInsert"
                          : "ObjectEditPoints";
                armed = Run(id);
            }

            // Edit Points is not a drawing tool waiting for a drag, so it does not stay
            // lit; everything else does, until something is drawn. A text box DOES wait
            // for one, so it stays lit with the rest.
            if (armed && index != DrawEditPoints)
            {
                _armedWith = Signature(_context);
                _draw.ArmedIndex = index;
            }
        }

        private bool Run(string id)
        {
            dynamic application = _context.Application;
            if (application == null) return false;
            try { application.CommandBars.ExecuteMso(id); return true; }
            catch (Exception ex) { Log.Error("running " + id, ex); return false; }
        }

        /// <summary>
        /// Arms one of the tools that the ribbon does not expose. See the class note:
        /// these have no idMso and are reached through the old control table instead.
        /// </summary>
        private bool RunLegacy(int id, string what)
        {
            dynamic application = _context.Application;
            if (application == null) return false;
            try
            {
                dynamic control = application.CommandBars.FindControl(
                    ControlButton, id, Type.Missing, Type.Missing);
                if (control == null)
                {
                    Log.Write("no legacy control " + id + " for " + what);
                    return false;
                }
                control.Execute();
                return true;
            }
            catch (Exception ex) { Log.Error("arming " + what, ex); return false; }
        }

        /// <summary>
        /// Enough of the selection to notice it changing. Names are unique on a slide,
        /// so the first one plus the count distinguishes a newly drawn shape from the
        /// one that happened to be selected when the tool was armed.
        /// </summary>
        private static string Signature(ShapeContext context)
        {
            if (context == null || !context.HasSelection) return "none";
            try { return context.Count + ":" + context.Range.Item(1).Name; }
            catch { return context.Count + ":?"; }
        }

        // ---------------- merging ----------------

        /// <summary>
        /// Converts the selected shape's TEXT into a vector outline, in place.
        ///
        /// SUBTRACT, WITH A HELPER PARKED OFF THE SLIDE. Measured against all five merge
        /// verbs on one text box reading "Bog" at 96pt:
        ///
        ///   Subtract, helper clear of the text -> ONE freeform, 215 nodes, 157x89,
        ///       which is the text's own bounding box. The helper is consumed.
        ///   Subtract, helper ACROSS the text   -> one freeform of 128 nodes: the helper
        ///       ate part of the letters. This is why the helper goes off the slide
        ///       rather than merely somewhere else on it.
        ///   Union / Combine                    -> one freeform of 626x312 -- the
        ///       helper's area is welded into the result's bounds.
        ///   Fragment                           -> EIGHT shapes, one per letter piece
        ///       plus the helper, which is the by-hand method and its clean-up.
        ///
        /// So Fragment was always the wrong verb, and the counters of B, o and g come out
        /// as holes without anything being deleted by hand.
        ///
        /// THE RESULT IS A MERGED FREEFORM, NOT A GROUP. It reads as a single object in
        /// the Selection pane, but Ungroup refuses it with "This member can only be
        /// accessed for a group" -- so it cannot be taken apart again. Duplicate first if
        /// the words may be needed.
        ///
        /// Names are the only handle that survives a merge: the ShapeRange this section
        /// holds is invalidated by the first conversion, so each shape is re-fetched from
        /// the slide by name.
        /// </summary>
        private void TextToShape()
        {
            if (_context.Range == null || !_context.HasSelection) return;

            dynamic slide;
            try { slide = _context.Application.ActiveWindow.View.Slide; }
            catch (Exception ex) { Log.Error("finding the slide to trace on", ex); return; }

            var names = new List<string>();
            try
            {
                for (int i = 1; i <= _context.Count; i++)
                    names.Add((string)_context.Range.Item(i).Name);
            }
            catch (Exception ex) { Log.Error("reading the selection to trace", ex); return; }

            var made = new List<string>();
            foreach (string name in names)
            {
                string result = TraceOne(slide, name);
                if (result != null) made.Add(result);
            }

            if (made.Count == 0) { Log.Write("PowerTrace: nothing had any text to trace"); return; }

            try
            {
                var picked = new object[made.Count];
                for (int i = 0; i < made.Count; i++) picked[i] = made[i];
                slide.Shapes.Range(picked).Select(true);
            }
            catch (Exception ex) { Log.Error("reselecting the traced shapes", ex); }

            Log.Write("PowerTrace: traced " + made.Count + " of " + names.Count);
        }

        /// <summary>One shape. Returns the resulting shape's name, or null if it was skipped.</summary>
        private string TraceOne(dynamic slide, string name)
        {
            dynamic shape;
            try { shape = slide.Shapes(name); }
            catch { return null; }

            string words = TextOf(shape);
            if (string.IsNullOrEmpty(words))
            {
                Log.Write("PowerTrace: '" + name + "' has no text -- skipped");
                return null;
            }

            var before = new HashSet<string>();
            try
            {
                int n = Convert.ToInt32(slide.Shapes.Count);
                for (int i = 1; i <= n; i++) before.Add((string)slide.Shapes.Item(i).Name);
            }
            catch (Exception ex) { Log.Error("listing the slide before tracing", ex); return null; }

            string helper = null;
            try
            {
                // FAR OFF THE SLIDE. Anywhere it could touch the letters and Subtract
                // cuts them; off the slide it cannot, whatever the text is doing.
                dynamic temp = slide.Shapes.AddShape(1, -4000f, -4000f, 60f, 40f);
                helper = (string)temp.Name;

                slide.Shapes.Range(new object[] { name, helper }).Select(true);
                if (!Run("ShapesSubtract")) return null;
            }
            catch (Exception ex)
            {
                Log.Error("tracing '" + name + "'", ex);
                // The helper outlives a failure, and an invisible rectangle parked off
                // the slide is exactly the kind of litter nobody finds later.
                if (helper != null)
                    try { slide.Shapes(helper).Delete(); } catch { }
                return null;
            }

            // THE MERGE DOES NOT KEEP THE NAME. Measured: a text box named TEXT came
            // back as "TextBox 3" -- the result is a NEW shape, so looking it up by the
            // name that went in finds nothing and throws. It is whatever the merge left
            // selected, with a name-diff as the fallback for a selection that is not
            // shapes.
            try
            {
                dynamic result = MergedResult(slide, before);
                if (result == null) { Log.Write("PowerTrace: the merge left nothing to find"); return null; }

                try { result.LockAspectRatio = -1; }
                catch (Exception ex) { Log.Error("locking the traced shape's aspect", ex); }

                // "TextBox 7" is a lie once it holds no text. The words it came from are
                // what makes the Selection pane readable.
                try { result.Name = ShapeNameFor(words); }
                catch { }
                return (string)result.Name;
            }
            catch (Exception ex) { Log.Error("finding the traced shape", ex); return null; }
        }

        /// <summary>
        /// The shape a merge just produced. It is a NEW shape with a default name, so
        /// the only reliable handles are the selection the merge leaves behind and, if
        /// that is not shapes, the one name on the slide that was not there before.
        /// </summary>
        private dynamic MergedResult(dynamic slide, HashSet<string> before)
        {
            try
            {
                dynamic selection = _context.Application.ActiveWindow.Selection;
                if (Convert.ToInt32(selection.Type) == 2 && Convert.ToInt32(selection.ShapeRange.Count) >= 1)
                    return selection.ShapeRange.Item(1);
            }
            catch { }

            try
            {
                int n = Convert.ToInt32(slide.Shapes.Count);
                for (int i = 1; i <= n; i++)
                {
                    dynamic candidate = slide.Shapes.Item(i);
                    if (!before.Contains((string)candidate.Name)) return candidate;
                }
            }
            catch (Exception ex) { Log.Error("finding what the merge produced", ex); }
            return null;
        }

        private static string TextOf(dynamic shape)
        {
            try
            {
                if (Convert.ToInt32(shape.HasTextFrame) == 0) return null;
                dynamic frame = shape.TextFrame;
                if (Convert.ToInt32(frame.HasText) == 0) return null;
                return ((string)frame.TextRange.Text ?? string.Empty).Trim();
            }
            catch { return null; }
        }

        private static string ShapeNameFor(string words)
        {
            string one = words.Replace("\r", " ").Replace("\n", " ").Trim();
            if (one.Length > 24) one = one.Substring(0, 24).TrimEnd() + "...";
            return one.Length == 0 ? "Traced text" : one;
        }

        private void Merge(int index)
        {
            if (_context.Range == null || _context.Count < 2) return;

            // The ribbon id, not ShapeRange.MergeShapes -- see the class note. It acts
            // on the current selection, which is the selection this section is showing.
            if (Run(MergeIds[index])) return;

            // Only if the ribbon refused. Kept because MergeShapes is the documented
            // call and may bind on a build where the dynamic conversion works.
            try { _context.Range.MergeShapes(MergeCommands[index]); }
            catch (Exception ex) { Log.Error("merging the shapes", ex); }
        }
    }
}
