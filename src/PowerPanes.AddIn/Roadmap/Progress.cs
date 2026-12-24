using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PowerPanes.AddIn.Panes;

namespace PowerPanes.AddIn.Roadmap
{
    /// <summary>
    /// Dims the Roadmap tiles for sections you have already presented, while the show runs.
    ///
    /// ## IT IS A SHAPE ON THE SLIDE NOW, NOT A WINDOW OVER THE SHOW
    ///
    /// The first version drew click-through windows on top of the slide show. It half
    /// worked, and the owner's report killed it on four counts at once: the rectangles were
    /// in the wrong place, they appeared before the zoom transition had finished, they took
    /// the keyboard focus so the next-slide button stopped working, and -- being topmost
    /// windows -- they were still sitting over other programs
    /// afterwards.
    ///
    /// Every one of those is the same root cause: the mark was outside PowerPoint. So it
    /// is inside now. **A rectangle is added to the Roadmap slide while that slide is off
    /// screen**, and every complaint answers itself:
    ///
    /// - position is in SLIDE coordinates, so there is no screen geometry to get wrong;
    /// - it cannot appear before the transition, because it is part of the slide the
    ///   transition is revealing -- which is what he asked for: "they should just fade in
    ///   After Previous, so after the Morph transition is complete";
    /// - nothing outside PowerPoint exists, so focus is never taken and nothing can
    ///   survive the show.
    ///
    /// ## THIS WAS MEASURED BEFORE IT WAS BUILT
    ///
    /// Editing a slide during a running show is the sort of thing that plainly might be
    /// refused, so it was tested first, twice. A rectangle added to slide 4 while slide 5
    /// was showing, with a Fade entrance, rendered when the show returned to slide 4: a
    /// screen capture of the show window counted 8,160 pixels of it. The second test
    /// clicked a real Zoom tile, added the rectangle while inside the section, and walked
    /// to the end -- the capture came back pure magenta from corner to corner, which is the
    /// mark filling the screen mid-zoom. It deletes again cleanly, leaving the slide's
    /// shape count where it started.
    ///
    /// ## THE DECK IS PUT BACK EXACTLY
    ///
    /// Everything added is named with <see cref="DimPrefix"/> and removed when the show
    /// ends -- and again when one STARTS, so a crash mid-presentation cannot leave marks in
    /// somebody's deck. The presentation's Saved flag is restored too, so this never turns
    /// a clean file into one PowerPoint offers to save.
    ///
    /// ## HOW IT KNOWS WHICH TILE, WITHOUT GUESSING
    ///
    /// Nothing on a Zoom tile says which section it points at. **The only way out of a
    /// Roadmap slide is to click a tile**, so the tile under the pointer is the one about
    /// to be used; it is remembered on every tick while the roadmap is up, so the answer is
    /// in hand before the zoom starts.
    ///
    /// That is also the only thing left that needs screen coordinates, and it is forgiving:
    /// it has to land inside a tile some 390 points wide, not on a pixel.
    /// </summary>
    internal sealed class Progress : IDisposable
    {
        /// <summary>
        /// Every shape this adds is named with it, which is what makes the clean-up
        /// complete rather than hopeful: nothing is remembered across a crash, so the name
        /// is the only durable record that a shape is ours.
        /// </summary>
        private const string DimPrefix = "!!PPDIM_";

        /// <summary>
        /// How opaque the dim is. 0.35 transparency is 65% black: unmistakable from the
        /// back of a room, and the tile is still legible under it, which matters because
        /// the point of a roadmap is seeing where you can go back to.
        ///
        /// It was 0.45 and the owner still reported seeing nothing at all. That turned out
        /// not to be the cause, but a mark whose whole job is to be noticed should not be
        /// the subtle end of anything.
        /// </summary>
        private const float Transparency = 0.35f;

        private const int TickMs = 150;
        private const int ShapeRectangle = 1;        // msoShapeRectangle
        private const int MsoFalse = 0;
        private const int ActionHyperlink = 7;       // ppActionHyperlink

        private readonly dynamic _application;
        private readonly Timer _tick;
        private readonly HashSet<string> _dimmed = new HashSet<string>();

        /// <summary>
        /// Which SECTIONS have been presented, by section index.
        ///
        /// THE UNIT IS THE SECTION, NOT THE CLICK, and that is the whole of this change.
        /// Marking the tile under the pointer only works when the pointer was on a tile --
        /// the owner: "sometimes people just click next if they decide to go on to the
        /// next section in order", and then nothing was marked at all. A section you have
        /// been inside is presented however you got there.
        /// </summary>
        private readonly HashSet<int> _presented = new HashSet<int>();

        /// <summary>
        /// Which section each tile points at, keyed as slide:shapeId.
        ///
        /// Nothing on a Zoom tile says this, so it is LEARNED: when the pointer was on a
        /// tile as the show left the roadmap, that tile goes where the show just went. It
        /// is also SEEDED in order, because for a deck PowerPath built the tiles were
        /// inserted in section order and that is nearly always right -- and anything the
        /// seed gets wrong, a single click on that tile corrects for good.
        /// </summary>
        private readonly Dictionary<string, int> _goesTo = new Dictionary<string, int>();

        private bool _running;
        private bool _complained;

        /// <summary>
        /// THE DECK BEING SHOWN, held while the show runs so that its end does not have to
        /// find it again. See <see cref="Running"/>.
        /// </summary>
        private dynamic _deck;
        private readonly Timer _after;
        private int _afterTries;
        private int _noWindow;
        private const int AfterMs = 400;
        private const int AfterLimit = 25;
        private const int NoWindowLimit = 13;        // about two seconds of ticks
        private int _previous = -1;

        /// <summary>The tile the pointer is over right now, and the slide it is on.</summary>
        private int _hoverSlide = -1;
        private int _hoverShape = -1;

        internal Progress(dynamic application)
        {
            _application = application;
            _tick = new Timer { Interval = TickMs };
            _tick.Tick += delegate { Pulse(); };
            _after = new Timer { Interval = AfterMs };
            _after.Tick += delegate { AfterShow(); };
        }

        internal static bool Enabled
        {
            get { return Settings.Read(Settings.ShowProgress, true); }
        }

        // ------------------------------------------------------------------ events

        /// <summary>
        /// A show has started or ended. <paramref name="about"/> is what came with the
        /// event: the show's window at the start, the presentation at the end.
        ///
        /// ## THE MARKS STAYED IN THE DECK, AND NOTHING SAID SO
        ///
        /// The owner, 2026-12-24: "It doesn't clear itself when the show ends". His log had
        /// two marks on the slide at the end of a show, the panes coming back, and then
        /// nothing at all -- no removal and no error -- until he pressed Clear the dim marks.
        /// The clean-up ran inside SlideShowEnd and began by asking PowerPoint which deck
        /// was showing. At that instant neither the show's window nor ActivePresentation
        /// need answer; the refusal was swallowed, null meant "no deck", and it returned
        /// in silence. (The silence is measured. That this was the refusal is the reading
        /// that fits it, not something the log could prove.)
        ///
        /// So three things, none of which depends on being right about the instant:
        /// the deck comes from the event, or from the reference held since the show began;
        /// the sweep is REPEATED after the show until the deck has been read and holds no
        /// marks; and every way of not managing it writes a line.
        /// </summary>
        internal void Running(bool running, object about)
        {
            _noWindow = 0;
            _previous = -1;
            _hoverSlide = -1;
            _hoverShape = -1;
            _complained = false;

            if (!running)
            {
                bool wasRunning = _running;
                _running = false;
                _tick.Stop();
                _dimmed.Clear();
                _presented.Clear();
                _goesTo.Clear();
                if (about != null) _deck = about;
                if (_deck == null) _deck = Presentation();
                if (!wasRunning && _deck == null) return;
                _afterTries = 0;
                AfterShow();
                return;
            }

            // CLEANED AT THE START AS WELL AS THE END. A show that crashed, or PowerPoint
            // closing mid-presentation, would otherwise leave marks behind in the deck --
            // and the next show would start with sections already dimmed.
            _after.Stop();
            _deck = null;
            try { if (about != null) _deck = ((dynamic)about).Presentation; }
            catch (Exception ex) { Log.Write("PowerPath progress: the show's window would not name its deck: " + ex.Message); }
            if (_deck == null) _deck = Presentation();
            if (_deck != null) Sweep(_deck);
            _dimmed.Clear();
            _presented.Clear();
            _goesTo.Clear();
            _running = true;
            if (!Enabled) return;
            Log.Write("PowerPath progress: watching the show");
            _tick.Start();
        }

        /// <summary>
        /// Sweeps the deck that was just shown, and keeps at it until it is clean.
        ///
        /// Tried once straight away, inside the event, because when PowerPoint does answer
        /// that is the soonest the marks can go. Then again on a timer until the show's
        /// window has gone AND a count of the marks comes back zero -- a count that could
        /// not be taken is not a zero.
        /// </summary>
        private void AfterShow()
        {
            _after.Stop();
            if (_running || _deck == null) return;

            Sweep(_deck);
            int left = Marks(_deck);
            if (left == 0 && ShowWindow() == null)
            {
                Log.Write("PowerPath progress: the show is over and the deck holds no dim marks");
                _deck = null;
                return;
            }

            if (++_afterTries >= AfterLimit)
            {
                Log.Write("PowerPath progress: gave up clearing the dim marks after the show; "
                          + (left < 0 ? "the deck could not be read" : left + " left"));
                _deck = null;
                return;
            }
            _after.Start();
        }

        /// <summary>How many dim marks a deck holds, or -1 when it could not be read.</summary>
        private static int Marks(dynamic presentation)
        {
            try
            {
                int found = 0;
                int count = Convert.ToInt32(presentation.Slides.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic shapes = presentation.Slides[i].Shapes;
                    for (int j = 1; j <= Convert.ToInt32(shapes.Count); j++)
                    {
                        string name = Convert.ToString(shapes[j].Name);
                        if (name != null && name.StartsWith(DimPrefix, StringComparison.Ordinal)) found++;
                    }
                }
                return found;
            }
            catch { return -1; }
        }

        /// <summary>
        /// PowerPoint says the slide changed. Kept because it costs nothing, but it is NOT
        /// what this relies on: measured against the owner's log across six shows, it never
        /// arrives for a Zoom.
        /// </summary>
        internal void Moved(object window)
        {
            Pulse();
        }

        private void Pulse()
        {
            if (!_running) return;
            if (!Enabled) return;

            try
            {
                dynamic window = ShowWindow();
                if (window == null)
                {
                    // THE END IS NOTICED HERE TOO. SlideShowEnd is an event, and one that
                    // never comes would otherwise leave this watching, and the marks in
                    // the deck, for as long as PowerPoint stays open.
                    if (++_noWindow >= NoWindowLimit) Running(false, null);
                    return;
                }
                _noWindow = 0;

                int now;
                try { now = Convert.ToInt32(window.View.Slide.SlideIndex); }
                catch
                {
                    // "No slide is currently in view": starting, ending or mid-transition.
                    return;
                }

                if (now != _previous)
                {
                    Moved(window.Presentation, _previous, now);
                    _hoverSlide = -1;
                    _hoverShape = -1;
                    _previous = now;
                    Arrived(window.Presentation, now);
                }

                Hover(window, now);
            }
            catch (Exception ex)
            {
                // ONCE PER SHOW. At seven ticks a second a repeating fault would bury the
                // log in minutes.
                if (!_complained)
                {
                    _complained = true;
                    Log.Error("PowerPath progress (further copies suppressed)", ex);
                }
            }
        }

        /// <summary>
        /// The show has gone from one slide to another. Everything this feature does
        /// happens here, and the order matters.
        ///
        /// 1. The section we have ARRIVED in counts as presented, however we got here.
        /// 2. If we have just left a Roadmap slide, that is the moment to write marks on
        ///    it -- it is off screen, so the edit cannot be seen happening.
        /// 3. A tile under the pointer as we left teaches us where that tile goes. This is
        ///    the only ground truth there is, so it overwrites the seeded guess.
        /// </summary>
        private void Moved(dynamic presentation, int from, int to)
        {
            int arrived = SectionOf(presentation, to);
            if (arrived > 0) _presented.Add(arrived);

            if (from < 1) return;
            dynamic leaving = presentation.Slides[from];
            List<dynamic> tiles = TileCommand.Tiles(leaving);
            if (tiles.Count == 0) return;

            Seed(presentation, from, tiles);
            if (_hoverSlide == from && _hoverShape > 0 && arrived > 0)
                _goesTo[Key(from, _hoverShape)] = arrived;

            foreach (dynamic tile in tiles)
            {
                string key = Key(from, tile);
                int section;
                if (!_goesTo.TryGetValue(key, out section)) continue;
                if (!_presented.Contains(section)) continue;
                int id;
                if (!Om.TryInt(delegate { return tile.Id; }, out id)) continue;
                Dim(presentation, from, id, FirstSlideOf(presentation, section));
            }
        }

        /// <summary>
        /// Guesses where each tile goes, ONCE, from the order of the sections.
        ///
        /// The tiles on a Roadmap slide, read across and then down, line up with the
        /// sections that FOLLOW the roadmap's own section. For a deck PowerPath built that
        /// is exactly right: the Section Zoom dialog lists sections in deck order and
        /// inserts them in that order.
        ///
        /// IT IS A SEED, NOT AN ANSWER. Anything it gets wrong -- a subset of sections
        /// ticked, a tile added by hand, sections reordered afterwards -- is corrected the
        /// first time that tile is actually clicked, because the pointer is ground truth
        /// and overwrites this. And it refuses rather than guessing when the counts cannot
        /// line up, which is the case it would be most likely to get wrong.
        /// </summary>
        private void Seed(dynamic presentation, int slideIndex, List<dynamic> tiles)
        {
            try
            {
                int mine = SectionOf(presentation, slideIndex);
                if (mine < 1) return;
                dynamic properties = presentation.SectionProperties;
                int sections = Convert.ToInt32(properties.Count);
                if (sections - mine < tiles.Count) return;      // not enough to go round

                var left = new double[tiles.Count];
                var top = new double[tiles.Count];
                var wide = new double[tiles.Count];
                var tall = new double[tiles.Count];
                for (int i = 0; i < tiles.Count; i++)
                {
                    left[i] = Convert.ToDouble(tiles[i].Left);
                    top[i] = Convert.ToDouble(tiles[i].Top);
                    wide[i] = Convert.ToDouble(tiles[i].Width);
                    tall[i] = Convert.ToDouble(tiles[i].Height);
                }
                int[] order = GridMath.ReadingOrder(left, top, wide, tall, tiles.Count);

                for (int cell = 0; cell < order.Length; cell++)
                {
                    string key = Key(slideIndex, tiles[order[cell]]);
                    if (_goesTo.ContainsKey(key)) continue;     // learned beats guessed
                    _goesTo[key] = mine + 1 + cell;
                }
            }
            catch (Exception ex) { Log.Error("guessing where the tiles go", ex); }
        }

        /// <summary>Which section a slide belongs to, or 0.</summary>
        private static int SectionOf(dynamic presentation, int slideIndex)
        {
            try
            {
                dynamic properties = presentation.SectionProperties;
                for (int i = 1; i <= Convert.ToInt32(properties.Count); i++)
                {
                    int first = Convert.ToInt32(properties.FirstSlide(i));
                    int count = Convert.ToInt32(properties.SlidesCount(i));
                    if (slideIndex >= first && slideIndex < first + count) return i;
                }
            }
            catch { }
            return 0;
        }

        private static int FirstSlideOf(dynamic presentation, int section)
        {
            try { return Convert.ToInt32(presentation.SectionProperties.FirstSlide(section)); }
            catch { return 0; }
        }

        /// <summary>
        /// Says, once per arrival, what is on the slide we have landed on.
        ///
        /// THIS EXISTS TO MAKE THE NEXT BUG REPORT INTO DATA. "Nothing is showing up" could
        /// mean the mark was never made, or was made and removed, or was made and is on
        /// screen and too faint to see -- and those need three different fixes. One line
        /// saying how many tiles and how many marks a Roadmap slide has at the moment it
        /// comes back separates them without anybody having to describe anything.
        /// </summary>
        private static void Arrived(dynamic presentation, int index)
        {
            try
            {
                dynamic slide = presentation.Slides[index];
                int tiles = TileCommand.Tiles(slide).Count;
                if (tiles == 0) return;

                int marks = 0;
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= Convert.ToInt32(shapes.Count); i++)
                {
                    string name = Convert.ToString(shapes[i].Name);
                    if (name != null && name.StartsWith(DimPrefix, StringComparison.Ordinal)) marks++;
                }
                Log.Write("PowerPath progress: on slide " + index + " with " + tiles
                          + " tile(s) and " + marks + " dim mark(s)");
            }
            catch { }
        }

        /// <summary>Notes which tile the pointer is over, while a Roadmap slide is up.</summary>
        private void Hover(dynamic window, int index)
        {
            dynamic presentation = window.Presentation;
            dynamic slide = presentation.Slides[index];
            List<dynamic> tiles = TileCommand.Tiles(slide);
            if (tiles.Count == 0) return;

            Rectangle frame = Frame(window);
            if (frame.IsEmpty) return;
            double slideW = Convert.ToDouble(presentation.PageSetup.SlideWidth);
            double slideH = Convert.ToDouble(presentation.PageSetup.SlideHeight);
            Point pointer = Cursor.Position;

            foreach (dynamic tile in tiles)
            {
                Rectangle box = Screen_(frame, slideW, slideH,
                                        Convert.ToDouble(tile.Left), Convert.ToDouble(tile.Top),
                                        Convert.ToDouble(tile.Width), Convert.ToDouble(tile.Height));
                if (box.IsEmpty || !box.Contains(pointer)) continue;
                int id;
                if (!Om.TryInt(delegate { return tile.Id; }, out id)) return;
                _hoverSlide = index;
                _hoverShape = id;
                return;
            }

            // THE POINTER IS OVER NO TILE, SO FORGET THE LAST ONE IT WAS OVER.
            //
            // It used to keep the stale answer, which meant hovering tile three, moving
            // away and pressing next marked tile three -- a wrong tile, from a pointer
            // position that had nothing to do with where the show went. That is the
            // "varying results" the owner saw.
            _hoverSlide = -1;
            _hoverShape = -1;
        }

        // ------------------------------------------------------------------ the mark

        /// <summary>
        /// Puts a dim rectangle over one tile. <paramref name="wentTo"/> is the slide the
        /// show has just jumped to, which is what the mark links back to.
        /// </summary>
        private void Dim(dynamic presentation, int slideIndex, int shapeId, int wentTo)
        {
            string key = slideIndex + ":" + shapeId;
            if (!_dimmed.Add(key)) return;

            bool wasSaved = Saved(presentation);
            try
            {
                dynamic slide = presentation.Slides[slideIndex];
                dynamic tile = ById(slide, shapeId);
                if (tile == null) return;

                // AND BY NAME TOO, not only by the set this instance remembers. Two copies
                // of the add-in in one PowerPoint -- which happens while testing, and would
                // happen to anybody running a second build -- each keep their own set and
                // would each add a mark. Measured: two !!PPDIM_10 rectangles on one tile.
                string name = DimPrefix + shapeId;
                if (Named(slide, name) != null) return;

                dynamic mark = slide.Shapes.AddShape(ShapeRectangle,
                    (float)Convert.ToDouble(tile.Left), (float)Convert.ToDouble(tile.Top),
                    (float)Convert.ToDouble(tile.Width), (float)Convert.ToDouble(tile.Height));
                mark.Name = name;
                mark.Fill.ForeColor.RGB = 0;             // black
                mark.Fill.Transparency = Transparency;
                mark.Line.Visible = MsoFalse;

                // A SHAPE ON TOP OF A TILE EATS THE CLICK, so the mark carries the jump
                // itself. Without this, clicking a section you have already been into would
                // land on the rectangle and simply advance the show -- the one thing a
                // roadmap must not do. We know exactly where that tile goes, because we
                // just watched the show go there.
                Link(mark, presentation, wentTo);

                // NO ENTRANCE ANIMATION AT ALL, AND THAT IS THE POINT.
                //
                // The owner asked for a fade After Previous. That was built, and nothing
                // appeared: an entrance animation keeps its shape INVISIBLE until it plays,
                // and on a slide resumed by Return to Zoom the main sequence has already
                // finished, so an effect appended to the end never runs. With Previous was
                // then measured working -- twice, through a real Return to Zoom -- and he
                // still saw nothing, which is the point at which an animation stops being
                // worth its risk.
                //
                // A shape with NO entrance is simply part of the slide. It cannot be hidden
                // by a sequence that did not replay, and it still cannot appear early,
                // because it arrives with the slide the transition is revealing. That was
                // the substance of the request; the fade was the garnish.
                Log.Write("PowerPath progress: dimmed tile " + key + ", which goes to slide " + wentTo);
            }
            catch (Exception ex) { Log.Error("dimming a tile", ex); }
            finally { Restore(presentation, wasSaved); }
        }

        private static void Link(dynamic mark, dynamic presentation, int slideIndex)
        {
            try
            {
                if (slideIndex < 1 || slideIndex > Convert.ToInt32(presentation.Slides.Count)) return;
                dynamic target = presentation.Slides[slideIndex];
                dynamic action = mark.ActionSettings[1];
                action.Action = ActionHyperlink;
                action.Hyperlink.SubAddress = Convert.ToString(target.SlideID) + ","
                                              + slideIndex + ",Section";
            }
            catch (Exception ex) { Log.Error("linking the dim mark", ex); }
        }

        /// <summary>
        /// Removes every dim mark from a deck and says how many went. Returns -1 if it
        /// could not look.
        ///
        /// By NAME, not by a list kept in memory: a list cannot survive PowerPoint being
        /// closed in the middle of a presentation, and the one thing this must never do is
        /// leave a stranger's rectangle in somebody's deck.
        ///
        /// ## WHY THIS IS PUBLIC AND STATIC
        ///
        /// A show that ends normally cleans up after itself -- <see cref="Running"/> sweeps
        /// at both ends, so the marks never reach a saved file. But SlideShowEnd is
        /// an event, and an event is a promise: PowerPoint closing mid-show, a crash, or an
        /// add-in reload while a show is running all skip it, and then the marks are in the
        /// deck with nothing watching any more. The owner asked for the button for exactly
        /// that case ("maybe we should make a button that clears them all at once"), and it
        /// needs no Progress instance and no running show to do its work -- which is the
        /// whole point, since the instance may be the thing that went away.
        ///
        /// It is SAFE TO PRESS AT ANY TIME. The marks are the add-in's own shapes, named
        /// with a prefix nothing else uses, so this cannot touch anybody's content; and the
        /// deck's dirty flag is put back, so clearing marks from a saved file leaves it
        /// saved.
        /// </summary>
        internal static int Sweep(dynamic presentation)
        {
            if (presentation == null) return -1;
            try
            {
                bool wasSaved = Saved(presentation);
                int removed = 0;
                int count = Convert.ToInt32(presentation.Slides.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic shapes = presentation.Slides[i].Shapes;
                    for (int j = Convert.ToInt32(shapes.Count); j >= 1; j--)
                    {
                        string name = Convert.ToString(shapes[j].Name);
                        if (name == null || !name.StartsWith(DimPrefix, StringComparison.Ordinal)) continue;
                        // Counted only when it went: a delete that was refused and counted
                        // anyway would be reported as a clean deck.
                        try { shapes[j].Delete(); removed++; }
                        catch (Exception ex) { Log.Error("removing a dim mark", ex); }
                    }
                }
                if (removed > 0) Log.Write("PowerPath progress: removed " + removed + " dim mark(s)");
                Restore(presentation, wasSaved);
                return removed;
            }
            catch (Exception ex) { Log.Error("clearing the dim marks", ex); return -1; }
        }

        /// <summary>
        /// Whether the deck had unsaved changes BEFORE we touched it. Adding and removing
        /// our own shapes must not turn a saved file into one PowerPoint offers to save on
        /// the way out of a presentation.
        /// </summary>
        private static bool Saved(dynamic presentation)
        {
            try { return Convert.ToInt32(presentation.Saved) != 0; }
            catch { return false; }
        }

        private static void Restore(dynamic presentation, bool wasSaved)
        {
            if (!wasSaved) return;
            try { presentation.Saved = -1; } catch { }
        }

        /// <summary>How a tile is identified: its slide and its shape id.</summary>
        private static string Key(int slideIndex, int shapeId)
        {
            return slideIndex + ":" + shapeId;
        }

        private static string Key(int slideIndex, dynamic shape)
        {
            int id;
            if (!Om.TryInt(delegate { return shape.Id; }, out id)) return slideIndex + ":?";
            return Key(slideIndex, id);
        }

        private static dynamic Named(dynamic slide, string name)
        {
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= Convert.ToInt32(shapes.Count); i++)
                    if (Convert.ToString(shapes[i].Name) == name) return shapes[i];
            }
            catch { }
            return null;
        }

        private static dynamic ById(dynamic slide, int shapeId)
        {
            dynamic shapes = slide.Shapes;
            for (int i = 1; i <= Convert.ToInt32(shapes.Count); i++)
            {
                int id;
                if (Om.TryInt(delegate { return shapes[i].Id; }, out id) && id == shapeId)
                    return shapes[i];
            }
            return null;
        }

        private dynamic ShowWindow()
        {
            try
            {
                dynamic windows = _application.SlideShowWindows;
                return Convert.ToInt32(windows.Count) > 0 ? windows[1] : null;
            }
            catch { return null; }
        }

        private dynamic Presentation()
        {
            try
            {
                dynamic window = ShowWindow();
                if (window != null) return window.Presentation;
                return _application.ActivePresentation;
            }
            catch { return null; }
        }

        // ------------------------------------------------------------------ geometry

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr value);
        private delegate bool EnumWindowsProc(IntPtr window, IntPtr value);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern int GetClassName(IntPtr window, StringBuilder text, int length);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr window, out Rect rect);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr window);

        [StructLayout(LayoutKind.Sequential)]
        private struct Rect { public int Left, Top, Right, Bottom; }

        /// <summary>
        /// PowerPoint's slide show window class. Measured 2026-12-02 by enumerating
        /// windows while a show was running: the show is a `screenClass` window, the
        /// editor is `PPTFrameClass`.
        /// </summary>
        private const string ShowClass = "screenClass";

        /// <summary>
        /// Where the show is, in screen pixels.
        ///
        /// ## BOTH SOURCES, BECAUSE EACH FIXES THE OTHER'S FAULT
        ///
        /// Two ways to answer this, and each has failed on its own:
        ///
        /// - **Enumerating `screenClass` windows** gives EXACT pixels and needs no display
        ///   scaling assumption, but has to choose, and taking the largest chose wrongly on
        ///   the owner's multi-monitor desk -- clicking tile one dimmed tile two.
        /// - **Converting `SlideShowWindow.Left/Top/Width/Height`**, which really are the
        ///   window in points, needs a pixels-per-point ratio, and `Graphics.FromHwnd(0)`
        ///   reports the PRIMARY screen's. A show on a differently scaled monitor is then
        ///   off by that ratio, which is a whole tile.
        ///
        /// So the object model says which window, and the window says where it is. The
        /// points are converted once at the primary screen's DPI purely to get a size to
        /// MATCH against; whichever real window is closest to that size wins, and its own
        /// rectangle is what gets used. Matching on size cannot be thrown by scaling,
        /// because a window that is twice as wide as expected is still the only candidate
        /// twice as wide as expected.
        /// </summary>
        private static Rectangle Frame(dynamic window)
        {
            Rectangle expected = FromPoints(window);
            List<Rectangle> found = ShowWindows();

            if (found.Count == 1) return found[0];
            if (found.Count > 1)
            {
                Rectangle best = Rectangle.Empty;
                double closest = double.MaxValue;
                foreach (Rectangle candidate in found)
                {
                    // Scored on SHAPE, not on size, so a scaling difference cannot decide
                    // it: presenter view's second window is a different shape, the
                    // audience screen is the one shaped like the show.
                    double want = expected.IsEmpty ? 0
                                : (double)expected.Width / Math.Max(1, expected.Height);
                    double have = (double)candidate.Width / Math.Max(1, candidate.Height);
                    double score = want <= 0 ? -candidate.Width * (double)candidate.Height
                                             : Math.Abs(Math.Log(have / want));
                    if (score < closest) { closest = score; best = candidate; }
                }
                if (!best.IsEmpty) return best;
            }
            return expected;
        }

        /// <summary>Every visible slide show window, in screen pixels.</summary>
        private static List<Rectangle> ShowWindows()
        {
            var found = new List<Rectangle>();
            try
            {
                EnumWindows(delegate (IntPtr window, IntPtr unused)
                {
                    var name = new StringBuilder(64);
                    GetClassName(window, name, name.Capacity);
                    if (name.ToString() != ShowClass || !IsWindowVisible(window)) return true;
                    Rect r;
                    if (GetWindowRect(window, out r) && r.Right > r.Left && r.Bottom > r.Top)
                        found.Add(Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom));
                    return true;
                }, IntPtr.Zero);
            }
            catch (Exception ex) { Log.Error("finding the slide show window", ex); }
            return found;
        }

        /// <summary>
        /// The show window as the object model describes it, converted at the primary
        /// screen's dots per inch. Exact when the show is on a screen at that scaling, and
        /// a size to match against when it is not.
        /// </summary>
        private static Rectangle FromPoints(dynamic window)
        {
            try
            {
                float dpi;
                using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) dpi = g.DpiX;
                double k = dpi / 72.0;
                double width = Convert.ToDouble(window.Width) * k;
                double height = Convert.ToDouble(window.Height) * k;
                if (width < 1 || height < 1) return Rectangle.Empty;
                return new Rectangle(
                    (int)Math.Round(Convert.ToDouble(window.Left) * k),
                    (int)Math.Round(Convert.ToDouble(window.Top) * k),
                    (int)Math.Round(width), (int)Math.Round(height));
            }
            catch { return Rectangle.Empty; }
        }

        /// <summary>
        /// A shape's slide position in screen pixels. The slide is centered in the show
        /// window and scaled to fit, so a 4:3 deck on a 16:9 screen is inset by the black
        /// bars. Driven from tools/check-roadmap.ps1 with plain numbers.
        /// </summary>
        internal static Rectangle Screen_(Rectangle frame, double slideW, double slideH,
                                          double left, double top, double width, double height)
        {
            if (frame.IsEmpty || slideW <= 0 || slideH <= 0) return Rectangle.Empty;

            double scale = Math.Min(frame.Width / slideW, frame.Height / slideH);
            double originX = frame.Left + (frame.Width - slideW * scale) / 2.0;
            double originY = frame.Top + (frame.Height - slideH * scale) / 2.0;

            return Rectangle.FromLTRB(
                (int)Math.Round(originX + left * scale),
                (int)Math.Round(originY + top * scale),
                (int)Math.Round(originX + (left + width) * scale),
                (int)Math.Round(originY + (top + height) * scale));
        }

        public void Dispose()
        {
            try { _tick.Stop(); _tick.Dispose(); } catch { }
            try { _after.Stop(); _after.Dispose(); } catch { }
            _deck = null;
        }
    }
}
