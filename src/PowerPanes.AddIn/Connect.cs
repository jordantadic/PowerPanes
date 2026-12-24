using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PowerPanes.AddIn.Canvas;
using PowerPanes.AddIn.Interop;
using PowerPanes.AddIn.Panes;
using PowerPanes.AddIn.Ribbon;
using PowerPanes.AddIn.VideoSegments;

namespace PowerPanes.AddIn
{
    /// <summary>
    /// The add-in itself. PowerPoint creates this class through COM, calls OnConnection, then
    /// asks for the ribbon XML. Ribbon callbacks arrive by name through IDispatch, which is why
    /// the class interface is AutoDual: with ClassInterfaceType.None the callbacks are invisible
    /// to PowerPoint and the buttons silently do nothing.
    /// </summary>
    [ComVisible(true)]
    [Guid("4194FE97-7064-41CD-9661-18A55D070949")]
    [ProgId(ProgIdName)]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        internal const string ProgIdName = "PowerPanes.AddIn";
        internal const string FriendlyName = "PowerPanes";
        private const string RibbonResourceName = "PowerPanes.AddIn.Ribbon.ribbon.xml";

        private dynamic _application;
        private dynamic _ribbon;
        private AppEventSink _events;
        private Roadmap.Progress _progress;
        private PaneHost _panes;
        private VideoDefaults _videos;
        private SlidePan _pan;
        private BoxSelect _box;
        private Shortcuts _shortcuts;
        private Updates _updates;

        // ---------------- IDTExtensibility2 ----------------

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst,
                                 ref Array custom)
        {
            try
            {
                _application = application;
                // The informational version carries the commit after a plus sign, which is
                // what tells two builds of the same number apart in a bug report.
                var build = (AssemblyInformationalVersionAttribute)Attribute.GetCustomAttribute(
                    Assembly.GetExecutingAssembly(), typeof(AssemblyInformationalVersionAttribute));
                Log.Write("connected (" + connectMode + "), version "
                          + (build != null ? build.InformationalVersion : "unknown"));

                _panes = new PaneHost(_application);
                // The panes appear seconds after the ribbon has asked whether they are
                // open, so they have to say when they arrive.
                _panes.PanesChanged = Refresh_;
                _panes.ShowIsOver = delegate { OnSlideShowRunning(false, null); };

                // THE PANE TOGGLES IN POWERPROPERTIES REACH THE PANES THROUGH HERE.
                //
                // Same arrangement as ActivateTab below, and for the same reason: the pane
                // is constructed by Office through CoCreateInstance, so it is handed no
                // reference to this add-in even though it is the same assembly in the same
                // process. Going through Connect rather than straight to PaneHost is what
                // keeps the ribbon's own toggles in step, since Refresh_ runs either way.
                ShowPane = delegate (string progId, bool visible)
                {
                    if (_panes != null) _panes.SetVisible(progId, visible);
                    Refresh_();
                };
                PaneShown = delegate (string progId)
                {
                    return _panes != null && _panes.IsVisible(progId);
                };
                RefreshRibbon = Refresh_;
                try { _updates = new Updates((object)_application, Refresh_); }
                catch (Exception ex) { Log.Error("starting the update check", ex); }
                HoldPaneWidth = delegate (string progId, int pixels)
                {
                    if (_panes != null) _panes.HoldWidth(progId, pixels);
                };

                // Owned here, not by PowerPause: the two New-video options are ribbon
                // settings and must hold whether or not PowerMove is open. A default that
                // stops applying because somebody closed a task pane is a default nobody
                // trusts -- the same reasoning as the slide pan below.
                try { _videos = new VideoDefaults(_application); }
                catch (Exception ex) { Log.Error("starting the inserted-video watch", ex); }

                // Owned here rather than by a pane: panning the slide has nothing to do
                // with either pane being open, and a feature that stops working because
                // somebody closed a task pane is a feature nobody trusts.
                try
                {
                    _pan = new SlidePan();
                    _pan.Attach(_application);
                    _box = new BoxSelect();
                    _box.Attach(_application);
                    _shortcuts = new Shortcuts();
                    _shortcuts.Attach();
                }
                catch (Exception ex) { Log.Error("starting the slide pan", ex); }

                // Events are advised here rather than in CTPFactoryAvailable so a failure to
                // listen cannot take the panes down with it, and the other way round.
                try
                {
                    _events = new AppEventSink(application);
                    _events.SelectionChanged += OnSelectionChanged;
                    _events.ShapeChanged += OnSelectionChanged;
                    _events.WindowActivated += OnWindowActivated;
                    _events.SlideShowRunning += OnSlideShowRunning;
                    _events.SlideShowMoved += OnSlideShowMoved;
                }
                catch (Exception ex)
                {
                    // Without events the panes still work -- they poll -- so this is a
                    // degraded start, not a failed one.
                    Log.Error("advising application events", ex);
                }
            }
            catch (Exception ex)
            {
                Log.Error("OnConnection", ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            try
            {
                if (_events != null) { _events.Dispose(); _events = null; }
                if (_updates != null) { _updates.Dispose(); _updates = null; }
                if (_shortcuts != null) { _shortcuts.Dispose(); _shortcuts = null; }
                if (_box != null) { _box.Dispose(); _box = null; }
                if (_pan != null) { _pan.Dispose(); _pan = null; }
                if (_videos != null) { _videos.Dispose(); _videos = null; }
                if (_panes != null) { _panes.Dispose(); _panes = null; }
                if (_progress != null) { _progress.Dispose(); _progress = null; }
            }
            catch (Exception ex) { Log.Error("OnDisconnection", ex); }

            _application = null;
            _ribbon = null;
            ActivateTab = null;
            ShowPane = null;
            PaneShown = null;
            RefreshRibbon = null;
            HoldPaneWidth = null;
            Log.Write("disconnected (" + removeMode + ")");
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnStartupComplete(ref Array custom)
        {
            // On a cold start PowerPoint can call CTPFactoryAvailable before there is any
            // document window to hang a pane on. By now there is.
            try { if (_panes != null && _panes.Wanted) _panes.EnsureForActiveWindow(); }
            catch (Exception ex) { Log.Error("OnStartupComplete", ex); }

            // THE TOGGLES ASK WHETHER A PANE IS OPEN, AND THE RIBBON ASKED TOO EARLY.
            // getPressed runs when the ribbon LOADS, which is before the panes exist, so
            // every button came up unpressed and nothing ever told it otherwise -- the
            // owner saw it on the Home tab copies after a restart, and the tab's own
            // buttons were just as wrong. One invalidate here, once the panes are up.
            Refresh_();
        }

        public void OnBeginShutdown(ref Array custom) { }

        // ---------------- ICustomTaskPaneConsumer ----------------

        public void CTPFactoryAvailable(object CTPFactoryInst)
        {
            try
            {
                if (_panes == null) _panes = new PaneHost(_application);
                _panes.FactoryAvailable(CTPFactoryInst);
            }
            catch (Exception ex) { Log.Error("CTPFactoryAvailable", ex); }
        }

        // ---------------- application events ----------------

        private void OnSelectionChanged()
        {
            if (_panes != null) _panes.Refresh();
        }

        private void OnWindowActivated(object window)
        {
            if (_panes != null && _panes.Wanted) _panes.EnsureForActiveWindow();
        }

        /// <summary>
        /// PowerPath's progress mark, made on first use rather than at startup: it costs a
        /// list and a couple of fields, and a presenter who never turns the feature on
        /// should never pay for the windows it would otherwise make ahead of time.
        /// </summary>
        private Roadmap.Progress Progress_
        {
            get
            {
                if (_progress == null && _application != null)
                    _progress = new Roadmap.Progress(_application);
                return _progress;
            }
        }

        private void OnSlideShowMoved(object window)
        {
            try { if (_progress != null) _progress.Moved(window); }
            catch (Exception ex) { Log.Error("OnSlideShowMoved", ex); }
        }

        private void OnSlideShowRunning(bool running, object about)
        {
            if (_panes != null) _panes.Suspend(running);

            // Asked for only when the feature is on, so the windows are never built for a
            // presenter who does not use it -- but ALWAYS told when a show ends, so a mark
            // left on screen by a run that was switched off mid-show still comes down.
            try
            {
                if (running && !Roadmap.Progress.Enabled) { if (_progress != null) _progress.Running(false, null); }
                else { var watcher = Progress_; if (watcher != null) watcher.Running(running, about); }
            }
            catch (Exception ex) { Log.Error("PowerPath progress", ex); }
            // The object model rejects most calls during a show, so a watch that kept
            // polling would be a steady drip of failures -- and nothing is inserted from
            // inside a slide show anyway.
            if (_videos != null) _videos.Suspend(running);
        }

        // ---------------- IRibbonExtensibility ----------------

        public string GetCustomUI(string ribbonID)
        {
            try
            {
                var assembly = Assembly.GetExecutingAssembly();
                using (Stream stream = assembly.GetManifestResourceStream(RibbonResourceName))
                {
                    if (stream == null)
                    {
                        Log.Write("ribbon resource not found; embedded names are: "
                                  + string.Join(", ", assembly.GetManifestResourceNames()));
                        return string.Empty;
                    }
                    using (var reader = new StreamReader(stream))
                    {
                        Log.Write("ribbon requested for " + ribbonID);
                        return reader.ReadToEnd();
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error("GetCustomUI", ex);
                return string.Empty;
            }
        }

        // ---------------- ribbon callbacks ----------------

        public void OnRibbonLoad(object ribbon)
        {
            _ribbon = ribbon;
            // SWITCHING RIBBON TABS IS A RIBBON PRIVILEGE. IRibbonUI.ActivateTabMso is the
            // only way to do it and the object only arrives here, so it is published for
            // the one caller that needs it -- PowerPlay's Effect Options, which has to put
            // PowerPoint on the Animations tab before PowerPoint will admit that its own
            // Effect Options command applies. See PlayPane.ShowEffectOptions.
            ActivateTab = ActivateTab_;
            Log.Write("ribbon loaded");
        }

        /// <summary>
        /// Brings a ribbon tab to the front, by idMso. Null until the ribbon has loaded.
        /// </summary>
        internal static Action<string> ActivateTab;

        /// <summary>Opens or closes one pane by ProgID. Null until the add-in has loaded.</summary>
        internal static Action<string, bool> ShowPane;

        /// <summary>Whether one pane is on screen right now. Null until the add-in has loaded.</summary>
        internal static Func<string, bool> PaneShown;

        /// <summary>Asks every ribbon control to read its state again. See <see cref="Panes.PaneMenu"/>.</summary>
        internal static Action RefreshRibbon;

        /// <summary>
        /// Pushes one pane back out to a width it must not go under. Null until the add-in
        /// has loaded. See <see cref="Panes.PaneHost.HoldWidth"/>.
        /// </summary>
        internal static Action<string, int> HoldPaneWidth;

        private void ActivateTab_(string idMso)
        {
            try { if (_ribbon != null) _ribbon.ActivateTabMso(idMso); }
            catch (Exception ex) { Log.Write("could not activate " + idMso + ": " + ex.Message); }
        }

        /// <summary>
        /// Both panes are meant to be on screen all the time, so these are toggles rather
        /// than buttons: pressed is the normal state, and unpressing one puts that pane
        /// away. One pair of callbacks serves both buttons, told apart by the control's id.
        /// </summary>
        public void OnTogglePane(object control, bool pressed)
        {
            try
            {
                if (_panes != null) _panes.SetVisible(PaneFor(control), pressed);
                // The same pane has a button on two tabs now, so pressing one has to tell
                // the other. Invalidating the whole ribbon is a handful of getPressed
                // calls and avoids keeping a list of ids in step with the XML.
                Refresh_();
            }
            catch (Exception ex) { Log.Error("OnTogglePane", ex); }
        }

        /// <summary>Asks every ribbon control to read its state again.</summary>
        private void Refresh_()
        {
            try { if (_ribbon != null) _ribbon.Invalidate(); }
            catch (Exception ex) { Log.Write("could not invalidate the ribbon: " + ex.Message); }
        }

        public bool GetPanePressed(object control)
        {
            try { return _panes != null && _panes.IsVisible(PaneFor(control)); }
            catch (Exception ex) { Log.Error("GetPanePressed", ex); return false; }
        }

        /// <summary>
        /// Which pane a ribbon button means.
        ///
        /// IRibbonControl.Id is late-bound here rather than typed, because this add-in
        /// deliberately carries no Office interop reference. An id that cannot be read falls
        /// back to the Format pane: that is the one that has always existed, so a silent
        /// failure leaves the old behavior rather than doing nothing at all.
        /// </summary>
        private static string PaneFor(object control)
        {
            try
            {
                dynamic ribbonControl = control;
                string id = (string)ribbonControl.Id;
                if (id == SelectionPaneButtonId) return Panes.SelectionPane.ProgIdName;
                if (id == MovePaneButtonId) return Panes.MovePane.ProgIdName;
                if (id == PlayPaneButtonId) return Panes.PlayPane.ProgIdName;
            }
            catch (Exception ex) { Log.Write("could not read the ribbon control id: " + ex.Message); }
            return Panes.FormatPane.ProgIdName;
        }

        private const string SelectionPaneButtonId = "ppSelectionPane";
        private const string MovePaneButtonId = "ppMovePane";
        private const string PlayPaneButtonId = "ppPlayPane";

        // ---------------- updates; see Updates ----------------

        public void OnUpdate(object control)
        {
            try { if (_updates != null) _updates.Pressed(); }
            catch (Exception ex) { Log.Error("OnUpdate", ex); }
        }

        public string GetUpdateLabel(object control)
        {
            try { return _updates != null ? _updates.Label : Updates.IdleLabel; }
            catch (Exception ex) { Log.Error("GetUpdateLabel", ex); return Updates.IdleLabel; }
        }

        public void OnToggleAutoUpdate(object control, bool pressed)
        {
            Settings.Write(Settings.CheckForUpdates, pressed);
        }

        public bool GetAutoUpdatePressed(object control)
        {
            return Settings.Read(Settings.CheckForUpdates, true);
        }

        // ---------------- the checkbox settings ----------------

        /// <summary>
        /// Which panes exist at the NEXT start, which is not the same question as which are
        /// on screen now -- see <see cref="Settings"/>. Nothing here opens or closes
        /// anything, deliberately: ticking "open PowerMove at startup" at four in the
        /// afternoon must not shove the slide across while somebody is working.
        /// </summary>
        public void OnToggleStartup(object control, bool pressed)
        {
            string setting = SettingFor(control);
            if (setting != null) Settings.Write(setting, pressed);
        }

        public bool GetStartupPressed(object control)
        {
            string setting = SettingFor(control);
            if (setting == Settings.StartupMove) return Settings.Read(setting, false);
            if (setting == Settings.StartupPlay) return Settings.Read(setting, false);
            if (setting == null) return false;
            return Settings.Read(setting, true);
        }

        public void OnToggleVideoOption(object control, bool pressed)
        {
            string setting = SettingFor(control);
            if (setting != null) Settings.Write(setting, pressed);
        }

        /// <summary>
        /// Takes every click-to-pause animation out of the whole deck.
        ///
        /// IT ASKS FIRST, AND THE NUMBER IN THE QUESTION IS THE REAL ONE. The count comes
        /// from the same walk that does the deleting, so the two cannot disagree -- a
        /// confirmation that says 12 and then removes 14 is worse than no confirmation.
        ///
        /// IT IS NOT UNDOABLE, AND THE DIALOG SAYS SO. Effects deleted through the object
        /// model do not reliably join PowerPoint's undo stack, and letting the owner find
        /// that out by pressing Ctrl+Z on a finished deck is not acceptable for a command
        /// that sweeps every slide at once. Saying nothing here would have been the easy
        /// choice and the wrong one.
        /// </summary>
        public void OnRemovePauses(object control)
        {
            try
            {
                dynamic presentation = null;
                try { presentation = _application.ActivePresentation; }
                catch { }
                if (presentation == null)
                {
                    MessageBox.Show("Open a presentation first.", "PowerPanes",
                                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                int slides;
                int found = MediaPause.RemoveFromPresentation(presentation, false, out slides);
                if (found == 0)
                {
                    MessageBox.Show("No click-to-pause animations in this presentation.",
                                    "PowerPanes", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    Log.Write("remove pauses: none found");
                    return;
                }

                string question =
                    "Remove " + found + " click-to-pause animation" + (found == 1 ? "" : "s")
                    + " from " + slides + " slide" + (slides == 1 ? "" : "s") + "?"
                    + Environment.NewLine + Environment.NewLine
                    + "These are the Pause effects PowerPoint pairs with each video, "
                    + "triggered by clicking the video itself. No other animation is touched."
                    + Environment.NewLine + Environment.NewLine
                    + "This cannot be undone with Ctrl+Z.";

                if (MessageBox.Show(question, "PowerPanes", MessageBoxButtons.OKCancel,
                                    MessageBoxIcon.Warning) != DialogResult.OK)
                {
                    Log.Write("remove pauses: " + found + " found, canceled by the owner");
                    return;
                }

                int removed = MediaPause.RemoveFromPresentation(presentation, out slides);
                Log.Write("remove pauses: removed " + removed + " of " + found
                          + " across " + slides + " slide(s)");

                if (removed != found)
                    MessageBox.Show("Removed " + removed + " of " + found
                                    + ". The rest could not be deleted -- see the log.",
                                    "PowerPanes", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            catch (Exception ex) { Log.Error("removing the deck's pauses", ex); }
        }

        /// <summary>Both New-video options default to ON -- the owner asked for both.</summary>
        public bool GetVideoOptionPressed(object control)
        {
            string setting = SettingFor(control);
            return setting != null && Settings.Read(setting, true);
        }

        /// <summary>
        /// How big the drawn buttons in the panes are.
        ///
        /// A LIST RATHER THAN A CHECKBOX, because the answer is not yes or no, and three
        /// named sizes are easier to reason about than a spinner that can land on 137%.
        ///
        /// THE INDEX IS CONVERTED TO A PERCENTAGE HERE AND NOWHERE ELSE. The ribbon hands
        /// back the position in the list, which means nothing to anything downstream, and
        /// storing a position would make the setting depend on the order of the items in a
        /// file that can be reordered. <see cref="Panes.PaneTheme"/> clamps whatever it
        /// finds, so a value from a future version with more steps cannot produce a pane
        /// too big to fix.
        /// </summary>
        public void OnPickScale(object control, string selectedId, int selectedIndex)
        {
            try
            {
                int scale = selectedIndex == 2 ? 150 : selectedIndex == 1 ? 125 : 100;
                Settings.WriteInt(Settings.ButtonScale, scale);
                if (_panes != null) _panes.Rebuild("the button scale is now " + scale + "%");
            }
            catch (Exception ex) { Log.Error("OnPickScale", ex); }
        }

        /// <summary>
        /// Dark or light for every Office app, not only the panes; see
        /// <see cref="OfficeTheme"/>. The panes are not touched here: PaneHost notices when
        /// Office's theme has changed, whoever changed it.
        /// </summary>
        public void OnToggleDark(object control, bool pressed)
        {
            try
            {
                OfficeTheme.SetDark(_application, pressed);
                // Nothing under way means nothing will change, so the button has to go back.
                if (!OfficeTheme.Busy) Refresh_();
            }
            catch (Exception ex) { Log.Error("OnToggleDark", ex); }
        }

        public bool GetDarkPressed(object control)
        {
            try { return OfficeTheme.IsDark(); }
            catch (Exception ex) { Log.Error("GetDarkPressed", ex); return false; }
        }

        /// <summary>
        /// The logo for the theme Office is in. Asked again whenever the ribbon is, which
        /// PaneHost arranges when the theme changes. Null leaves the button with its label.
        /// </summary>
        public object GetLogo(object control)
        {
            try { return Logo.Draw(OfficeTheme.IsDark()); }
            catch (Exception ex) { Log.Error("GetLogo", ex); return null; }
        }

        public string GetLogoTip(object control)
        {
            try { return Logo.Tip(); }
            catch (Exception ex) { Log.Error("GetLogoTip", ex); return string.Empty; }
        }

        /// <summary>Opens the website, or shows the version while there is none.</summary>
        public void OnLogo(object control)
        {
            try
            {
                if (Logo.Website.Length > 0)
                {
                    System.Diagnostics.Process.Start(Logo.Website);
                    return;
                }
                MessageBox.Show(Host.Owner(_application), "PowerPanes " + Logo.Version(),
                                "PowerPanes", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex) { Log.Error("OnLogo", ex); }
        }

        public int GetScaleIndex(object control)
        {
            try
            {
                int scale = Settings.ReadInt(Settings.ButtonScale, 100);
                return scale == 150 ? 2 : scale == 125 ? 1 : 0;
            }
            catch (Exception ex) { Log.Error("GetScaleIndex", ex); return 0; }
        }

        /// <summary>
        /// Which stored setting a checkbox means.
        ///
        /// ONE LOOKUP FOR ALL FIVE, told apart by the control's id, the same way the three
        /// pane toggles share a pair of callbacks. An id that cannot be read returns null
        /// and the callback does nothing at all -- for a setting, doing nothing is the only
        /// safe answer to "which one was that?", where the pane toggles can fall back to a
        /// pane because showing the wrong pane is visible and harmless.
        /// </summary>
        private static string SettingFor(object control)
        {
            try
            {
                dynamic ribbonControl = control;
                string id = (string)ribbonControl.Id;
                switch (id)
                {
                    case "ppStartMove": return Settings.StartupMove;
                    case "ppStartPlay": return Settings.StartupPlay;
                    case "ppStartProperties": return Settings.StartupProperties;
                    case "ppStartLayers": return Settings.StartupLayers;
                    case "ppMuteNewVideos": return Settings.MuteNewVideos;
                    case "ppAutoPlayNewVideos": return Settings.AutoPlayNewVideos;
                }
                Log.Write("no setting is bound to the ribbon control " + id);
            }
            catch (Exception ex) { Log.Write("could not read the ribbon control id: " + ex.Message); }
            return null;
        }
    }
}
