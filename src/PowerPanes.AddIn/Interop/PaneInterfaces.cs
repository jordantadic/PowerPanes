using System;
using System.Runtime.InteropServices;

namespace PowerPanes.AddIn.Interop
{
    // Everything a custom task pane needs from Office, plus PowerPoint's application event
    // interface. Declared here for the same reason as OfficeInterfaces.cs: no PIAs, no
    // COMReference, nothing but the .NET SDK.
    //
    // ALL OF THESE MIRROR PIA METADATA READ BY REFLECTION on 2026-11-26, from
    // office 15.0.0.0 and Microsoft.Office.Interop.PowerPoint 15.0.0.0. The pattern that
    // already cost this project a day is worth repeating: a wrong attribute does not fail
    // the build, it makes PowerPoint quietly refuse the interface, with nothing in our log.

    /// <summary>
    /// Office asks the add-in for this after OnConnection. Answering it is the whole
    /// mechanism: the factory it hands over is the only way to create a task pane.
    /// </summary>
    [ComImport]
    [Guid("000C033E-0000-0000-C000-000000000046")]
    [TypeLibType(TypeLibTypeFlags.FDual | TypeLibTypeFlags.FNonExtensible | TypeLibTypeFlags.FDispatchable)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)]
        void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.IDispatch)] object CTPFactoryInst);
    }

    /// <summary>
    /// PowerPoint's application events, as a connection point sink.
    ///
    /// Every one of the 33 methods is declared, in the original order and with the original
    /// dispids, because this is a DUAL interface: Office is entitled to call through the
    /// vtable rather than through Invoke, and a vtable is positional. Dropping the events we
    /// do not care about would silently shift every slot after the gap.
    /// </summary>
    [ComImport]
    [Guid("914934C2-5A91-11CF-8700-00AA0060263B")]
    [TypeLibType(TypeLibTypeFlags.FDispatchable)]
    public interface EApplicationEvents
    {
        [DispId(2001)] void WindowSelectionChange([In, MarshalAs(UnmanagedType.IDispatch)] object Sel);
        [DispId(2002)] void WindowBeforeRightClick([In, MarshalAs(UnmanagedType.IDispatch)] object Sel, ref bool Cancel);
        [DispId(2003)] void WindowBeforeDoubleClick([In, MarshalAs(UnmanagedType.IDispatch)] object Sel, ref bool Cancel);
        [DispId(2004)] void PresentationClose([In, MarshalAs(UnmanagedType.IDispatch)] object Pres);
        [DispId(2005)] void PresentationSave([In, MarshalAs(UnmanagedType.IDispatch)] object Pres);
        [DispId(2006)] void PresentationOpen([In, MarshalAs(UnmanagedType.IDispatch)] object Pres);
        [DispId(2007)] void NewPresentation([In, MarshalAs(UnmanagedType.IDispatch)] object Pres);
        [DispId(2008)] void PresentationNewSlide([In, MarshalAs(UnmanagedType.IDispatch)] object Sld);
        [DispId(2009)] void WindowActivate([In, MarshalAs(UnmanagedType.IDispatch)] object Pres, [In, MarshalAs(UnmanagedType.IDispatch)] object Wn);
        [DispId(2010)] void WindowDeactivate([In, MarshalAs(UnmanagedType.IDispatch)] object Pres, [In, MarshalAs(UnmanagedType.IDispatch)] object Wn);
        [DispId(2011)] void SlideShowBegin([In, MarshalAs(UnmanagedType.IDispatch)] object Wn);
        [DispId(2012)] void SlideShowNextBuild([In, MarshalAs(UnmanagedType.IDispatch)] object Wn);
        [DispId(2013)] void SlideShowNextSlide([In, MarshalAs(UnmanagedType.IDispatch)] object Wn);
        [DispId(2014)] void SlideShowEnd([In, MarshalAs(UnmanagedType.IDispatch)] object Pres);
        [DispId(2015)] void PresentationPrint([In, MarshalAs(UnmanagedType.IDispatch)] object Pres);
        [DispId(2016)] void SlideSelectionChanged([In, MarshalAs(UnmanagedType.IDispatch)] object SldRange);
        [DispId(2017)] void ColorSchemeChanged([In, MarshalAs(UnmanagedType.IDispatch)] object SldRange);
        [DispId(2018)] void PresentationBeforeSave([In, MarshalAs(UnmanagedType.IDispatch)] object Pres, ref bool Cancel);
        [DispId(2019)] void SlideShowNextClick([In, MarshalAs(UnmanagedType.IDispatch)] object Wn, [In, MarshalAs(UnmanagedType.IDispatch)] object nEffect);
        [DispId(2020)] void AfterNewPresentation([In, MarshalAs(UnmanagedType.IDispatch)] object Pres);
        [DispId(2021)] void AfterPresentationOpen([In, MarshalAs(UnmanagedType.IDispatch)] object Pres);
        [DispId(2022)] void PresentationSync([In, MarshalAs(UnmanagedType.IDispatch)] object Pres, int SyncEventType);
        [DispId(2023)] void SlideShowOnNext([In, MarshalAs(UnmanagedType.IDispatch)] object Wn);
        [DispId(2024)] void SlideShowOnPrevious([In, MarshalAs(UnmanagedType.IDispatch)] object Wn);
        [DispId(2025)] void PresentationBeforeClose([In, MarshalAs(UnmanagedType.IDispatch)] object Pres, ref bool Cancel);
        [DispId(2026)] void ProtectedViewWindowOpen([In, MarshalAs(UnmanagedType.IDispatch)] object ProtViewWindow);
        [DispId(2027)] void ProtectedViewWindowBeforeEdit([In, MarshalAs(UnmanagedType.IDispatch)] object ProtViewWindow, ref bool Cancel);
        [DispId(2028)] void ProtectedViewWindowBeforeClose([In, MarshalAs(UnmanagedType.IDispatch)] object ProtViewWindow, int ProtectedViewCloseReason, ref bool Cancel);
        [DispId(2029)] void ProtectedViewWindowActivate([In, MarshalAs(UnmanagedType.IDispatch)] object ProtViewWindow);
        [DispId(2030)] void ProtectedViewWindowDeactivate([In, MarshalAs(UnmanagedType.IDispatch)] object ProtViewWindow);
        [DispId(2031)] void PresentationCloseFinal([In, MarshalAs(UnmanagedType.IDispatch)] object Pres);
        [DispId(2032)] void AfterDragDropOnSlide([In, MarshalAs(UnmanagedType.IDispatch)] object Sld, float X, float Y);
        [DispId(2033)] void AfterShapeSizeChange([In, MarshalAs(UnmanagedType.IDispatch)] object shp);
    }

    /// <summary>
    /// What the add-in calls on the pane control. Declaring a small interface and pointing
    /// ComDefaultInterface at it keeps the control off ClassInterfaceType.AutoDual, which on
    /// a UserControl would expose several hundred inherited members to COM.
    /// </summary>
    [ComVisible(true)]
    [Guid("2E5B2C64-9A6E-4C1B-9D6A-7E9F3B4C1A20")]
    public interface IHostedPane
    {
        void Attach([MarshalAs(UnmanagedType.IDispatch)] object application);
        void Detach();
        void RefreshFromSelection();
    }
}
