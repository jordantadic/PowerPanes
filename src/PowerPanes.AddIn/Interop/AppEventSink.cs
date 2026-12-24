using System;
using System.Runtime.InteropServices;
using COM = System.Runtime.InteropServices.ComTypes;

namespace PowerPanes.AddIn.Interop
{
    /// <summary>
    /// Listens to PowerPoint's application events and raises plain .NET events for the two
    /// that matter to a pane: the selection changed, and a shape was resized.
    ///
    /// Office hands events out through a connection point rather than a callback the add-in
    /// registers, so the sink is advised once on connect and must be unadvised on disconnect
    /// -- an advised sink is a reference PowerPoint holds on us, and a reference PowerPoint
    /// holds is exactly what stops the process exiting.
    /// </summary>
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    public class AppEventSink : EApplicationEvents, IDisposable
    {
        private COM.IConnectionPoint _point;
        private int _cookie;

        internal event Action SelectionChanged;
        internal event Action ShapeChanged;
        internal event Action<object> WindowActivated;
        
        /// <summary>
        /// A show has started (true) or ended (false). The second argument is what PowerPoint
        /// handed over with the event: the SlideShowWindow on the way in, the PRESENTATION on
        /// the way out. It is passed on because by the time SlideShowEnd arrives the show's
        /// window may already refuse questions, and then this is the only reliable way to
        /// know which deck was being shown.
        /// </summary>
        internal event Action<bool, object> SlideShowRunning;

        /// <summary>
        /// The show moved to another slide, with the SlideShowWindow as its argument.
        /// Raised for a Zoom too, which is what PowerPath's progress mark needs -- a zoom
        /// is a slide change like any other as far as this event is concerned.
        /// </summary>
        internal event Action<object> SlideShowMoved;

        public AppEventSink(object application)
        {
            var container = application as COM.IConnectionPointContainer;
            if (container == null) throw new InvalidOperationException(
                "PowerPoint's Application does not expose connection points.");

            Guid iid = typeof(EApplicationEvents).GUID;
            container.FindConnectionPoint(ref iid, out _point);
            _point.Advise(this, out _cookie);
            Log.Write("application events advised (cookie " + _cookie + ")");
        }

        public void Dispose()
        {
            try
            {
                if (_point != null && _cookie != 0)
                {
                    _point.Unadvise(_cookie);
                    Log.Write("application events unadvised");
                }
            }
            catch (Exception ex) { Log.Error("AppEventSink.Dispose", ex); }
            finally
            {
                if (_point != null) { Marshal.ReleaseComObject(_point); _point = null; }
                _cookie = 0;
            }
        }

        // Nothing here may throw. An exception escaping a connection point sink surfaces
        // inside PowerPoint, which is one of the ways Office decides to disable an add-in.
        private static void Safe(Action handler, string what)
        {
            try { if (handler != null) handler(); }
            catch (Exception ex) { Log.Error("event " + what, ex); }
        }

        public void WindowSelectionChange(object Sel) { Safe(SelectionChanged, "WindowSelectionChange"); }
        public void SlideSelectionChanged(object SldRange) { Safe(SelectionChanged, "SlideSelectionChanged"); }
        public void AfterShapeSizeChange(object shp) { Safe(ShapeChanged, "AfterShapeSizeChange"); }
        public void AfterDragDropOnSlide(object Sld, float X, float Y) { Safe(ShapeChanged, "AfterDragDropOnSlide"); }

        public void WindowActivate(object Pres, object Wn)
        {
            try { var h = WindowActivated; if (h != null) h(Wn); }
            catch (Exception ex) { Log.Error("event WindowActivate", ex); }
        }

        public void SlideShowBegin(object Wn) { Show(true, Wn); }
        public void SlideShowEnd(object Pres) { Show(false, Pres); }

        private void Show(bool running, object about)
        {
            try { var h = SlideShowRunning; if (h != null) h(running, about); }
            catch (Exception ex) { Log.Error("event SlideShowRunning", ex); }
        }

        // --- the rest of the interface, present only so the vtable keeps its shape ---

        public void WindowBeforeRightClick(object Sel, ref bool Cancel) { }
        public void WindowBeforeDoubleClick(object Sel, ref bool Cancel) { }
        public void PresentationClose(object Pres) { }
        public void PresentationSave(object Pres) { }
        public void PresentationOpen(object Pres) { }
        public void NewPresentation(object Pres) { }
        public void PresentationNewSlide(object Sld) { }
        public void WindowDeactivate(object Pres, object Wn) { }
        public void SlideShowNextBuild(object Wn) { }
        public void SlideShowNextSlide(object Wn)
        {
            try { var h = SlideShowMoved; if (h != null) h(Wn); }
            catch (Exception ex) { Log.Error("event SlideShowNextSlide", ex); }
        }
        public void PresentationPrint(object Pres) { }
        public void ColorSchemeChanged(object SldRange) { }
        public void PresentationBeforeSave(object Pres, ref bool Cancel) { }
        public void SlideShowNextClick(object Wn, object nEffect) { }
        public void AfterNewPresentation(object Pres) { }
        public void AfterPresentationOpen(object Pres) { }
        public void PresentationSync(object Pres, int SyncEventType) { }
        public void SlideShowOnNext(object Wn) { }
        public void SlideShowOnPrevious(object Wn) { }
        public void PresentationBeforeClose(object Pres, ref bool Cancel) { }
        public void ProtectedViewWindowOpen(object ProtViewWindow) { }
        public void ProtectedViewWindowBeforeEdit(object ProtViewWindow, ref bool Cancel) { }
        public void ProtectedViewWindowBeforeClose(object ProtViewWindow, int ProtectedViewCloseReason, ref bool Cancel) { }
        public void ProtectedViewWindowActivate(object ProtViewWindow) { }
        public void ProtectedViewWindowDeactivate(object ProtViewWindow) { }
        public void PresentationCloseFinal(object Pres) { }
    }
}
