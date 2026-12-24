using System;
using System.Collections.Generic;
using System.Text;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>One shape on the slide, as the Selection pane needs to know it.</summary>
    internal class ShapeNode
    {
        internal dynamic Shape;
        internal dynamic Container;      // the Shapes or GroupItems collection it lives in
        internal string Name = string.Empty;
        internal string Path = string.Empty;
        internal int Z;                  // ZOrderPosition: unique across the whole slide
        internal int ContainerIndex;     // its 1-based place in Container, for Range(...)
        internal int Type;
        internal bool IsGroup;
        internal bool Visible = true;
        internal bool Locked;
        /// <summary>
        /// msoAutoShapeType. Only read, and only meaningful, when Type is msoAutoShape;
        /// -2 is msoShapeMixed and 0 means it was never asked.
        /// </summary>
        internal int AutoType;

        internal int Depth;
        internal ShapeNode Parent;
        internal readonly List<ShapeNode> Children = new List<ShapeNode>();
        internal bool Expanded;
        internal bool Selected;

        /// <summary>The siblings this node can be reordered among. Never null.</summary>
        internal List<ShapeNode> Siblings
        {
            get { return Parent != null ? Parent.Children : _roots; }
        }

        private List<ShapeNode> _roots;
        internal void SetRoots(List<ShapeNode> roots) { _roots = roots; }

        /// <summary>
        /// Which glyph stands for this shape in the list.
        ///
        /// Shape.Type DOES NOT TELL A RECTANGLE FROM AN OVAL. Both are msoAutoShape (1),
        /// so everything drawn with the shape tools fell through to one generic
        /// rectangle -- an oval, a rounded rectangle and a rectangle were three
        /// identical rows. AutoShapeType is the property that separates them, and it
        /// only means anything when Type is msoAutoShape.
        ///
        /// FREEFORM HAD THE SAME GLYPH AS A CONNECTOR, which is worse than generic: a
        /// straight connector and a freeform are different things and the list said they
        /// were the same. msoFreeform is a shape TYPE of its own (5) -- not to be
        /// confused with msoShapeRoundedRectangle, which is AUTO-shape type 5. The two
        /// fives are in different enumerations and sit next to each other in this
        /// switch, so they are spelt out.
        ///
        /// The four it can now name -- line, oval, rounded rectangle, freeform -- are
        /// deliberately the four the Shapes section offers. What the pane can draw, the
        /// list can identify.
        /// </summary>
        internal Icon Glyph
        {
            get
            {
                switch (Type)
                {
                    case 6: return Icon.ObjGroup;         // msoGroup
                    case 3: return Icon.ObjChart;
                    case 19: return Icon.ObjTable;
                    case 24: return Icon.ObjSmartArt;
                    case 13:                              // msoPicture
                    case 11: return Icon.ObjPicture;      // msoLinkedPicture
                    case 16: return Icon.ObjMedia;
                    case 17: return Icon.ObjText;         // msoTextBox
                    case 14: return Icon.ObjPlaceholder;
                    case 9: return Icon.ObjLine;          // msoLine, which connectors are
                    case 5: return Icon.ShapeFreeform;    // msoFreeform (a SHAPE type)
                    case 1: return AutoShapeGlyph;        // msoAutoShape: ask which one
                    default: return Icon.ObjShape;
                }
            }
        }

        /// <summary>
        /// msoAutoShapeType, for the handful worth telling apart. Anything else is left
        /// generic on purpose: there are 180-odd auto shapes and a list of 180 glyphs
        /// nobody recognizes is worse than one rectangle everybody reads as "a shape".
        /// </summary>
        private Icon AutoShapeGlyph
        {
            get
            {
                switch (AutoType)
                {
                    case 9: return Icon.ShapeOval;        // msoShapeOval
                    case 5: return Icon.ShapeRounded;     // msoShapeRoundedRectangle
                    default: return Icon.ObjShape;
                }
            }
        }
    }

    /// <summary>
    /// Reads a slide into a tree of ShapeNodes.
    ///
    /// TWO ORDERING TRAPS, both measured. The top-level Shapes collection happens to come
    /// back in z-order, but a group's GroupItems comes back in CREATION order -- bringing a
    /// child to the front changes its ZOrderPosition and leaves GroupItems exactly as it
    /// was. So everything is sorted by ZOrderPosition, and FRONT-MOST FIRST, which is the
    /// way PowerPoint's own Selection pane reads.
    ///
    /// ZOrderPosition is unique across the whole slide, children included -- a four-member
    /// slide with one three-member group numbers 1 to 7 -- which makes it a safer identity
    /// than the name. Names are not unique and the owner renames things.
    /// </summary>
    internal static class ShapeTree
    {
        private const int MaxDepth = 12;

        internal static List<ShapeNode> Read(dynamic shapes, HashSet<string> expanded,
                                             out string signature)
        {
            var builder = new StringBuilder();
            var roots = ReadInto(shapes, null, 0, string.Empty, expanded, builder);
            foreach (ShapeNode node in roots) node.SetRoots(roots);
            signature = builder.ToString();
            return roots;
        }

        private static List<ShapeNode> ReadInto(dynamic collection, ShapeNode parent, int depth,
                                                string parentPath, HashSet<string> expanded,
                                                StringBuilder signature)
        {
            var nodes = new List<ShapeNode>();
            if (depth > MaxDepth) return nodes;

            int count;
            try { count = (int)collection.Count; }
            catch { return nodes; }

            for (int i = 1; i <= count; i++)
            {
                dynamic shape;
                try { shape = collection[i]; }
                catch { continue; }

                var node = new ShapeNode
                {
                    Shape = shape, Container = collection, ContainerIndex = i,
                    Depth = depth, Parent = parent
                };
                try { node.Name = (string)shape.Name; }
                catch { node.Name = "(unnamed)"; }

                double value;
                node.Z = Om.TryNumber(delegate { return shape.ZOrderPosition; }, out value) ? (int)value : i;
                node.Type = Om.TryNumber(delegate { return shape.Type; }, out value) ? (int)value : 1;

                // ONLY FOR AUTO SHAPES. Reading AutoShapeType off a picture or a group is
                // a COM call per row that answers nothing, and this runs for every shape
                // on the slide every time the selection changes.
                node.AutoType = node.Type == 1
                    && Om.TryNumber(delegate { return shape.AutoShapeType; }, out value)
                    ? (int)value : 0;
                node.Visible = !Om.TryNumber(delegate { return shape.Visible; }, out value) || value != 0;
                node.Locked = Om.TryNumber(delegate { return shape.Locked; }, out value) && value != 0;
                node.IsGroup = node.Type == 6;
                node.Path = parentPath + "/" + i + ":" + node.Name;
                node.Expanded = node.IsGroup && expanded.Contains(node.Path);

                signature.Append(node.Path).Append('|').Append(node.Z).Append('|')
                         .Append(node.Visible ? '1' : '0').Append(node.Locked ? '1' : '0')
                         .Append('|').Append(node.Type).Append(',').Append(node.AutoType)
                         .Append(';');

                if (node.IsGroup)
                {
                    dynamic kids = null;
                    try { kids = shape.GroupItems; }
                    catch { }
                    if (kids != null)
                        node.Children.AddRange(ReadInto(kids, node, depth + 1, node.Path, expanded, signature));
                }

                nodes.Add(node);
            }

            // Front-most first, like PowerPoint's own pane.
            nodes.Sort(delegate (ShapeNode a, ShapeNode b) { return b.Z.CompareTo(a.Z); });
            return nodes;
        }

        /// <summary>The rows actually on screen: a group's children only while it is open.</summary>
        internal static List<ShapeNode> Flatten(List<ShapeNode> roots)
        {
            var rows = new List<ShapeNode>();
            Walk(roots, rows);
            return rows;
        }

        private static void Walk(List<ShapeNode> nodes, List<ShapeNode> into)
        {
            foreach (ShapeNode node in nodes)
            {
                into.Add(node);
                if (node.IsGroup && node.Expanded) Walk(node.Children, into);
            }
        }

        internal static void EachGroup(List<ShapeNode> nodes, Action<ShapeNode> action)
        {
            foreach (ShapeNode node in nodes)
            {
                if (!node.IsGroup) continue;
                action(node);
                EachGroup(node.Children, action);
            }
        }
    }
}
