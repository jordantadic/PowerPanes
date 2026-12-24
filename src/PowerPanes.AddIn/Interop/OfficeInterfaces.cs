using System;
using System.Runtime.InteropServices;

namespace PowerPanes.AddIn.Interop
{
    // The two interfaces Office needs from an add-in. They normally come from the primary
    // interop assemblies (Extensibility.dll and office.dll), but are declared here so the
    // project builds with nothing but the .NET SDK: a COMReference needs the .NET Framework
    // build of MSBuild, and referencing a PIA hard-codes a machine-specific path.
    //
    // These declarations MIRROR THE PIA METADATA EXACTLY, read out of Extensibility 7.0.3300.0
    // and office 15.0.0.0 by reflection on 2026-11-24. Getting an attribute wrong does not
    // fail the build: PowerPoint simply refuses to load the add-in, with nothing in our own
    // log, because the failure happens in the interop stub before any of our code runs.
    // Two specifics are worth keeping in mind:
    //
    //   * NEITHER interface carries [InterfaceType]. The default for a ComImport interface is
    //     InterfaceIsDual, which is what the PIAs use. Declaring InterfaceIsIDispatch instead
    //     leaves the wrapper with no vtable past IDispatch, and the add-in never loads.
    //   * `custom` is a ByRef SAFEARRAY(VARIANT): `ref Array` with SafeArraySubType VT_VARIANT.
    //     A plain `ref object[]` is not the same thing to the marshaller.

    public enum ext_ConnectMode
    {
        ext_cm_AfterStartup = 0,
        ext_cm_Startup = 1,
        ext_cm_External = 2,
        ext_cm_CommandLine = 3,
        ext_cm_Solution = 4,
        ext_cm_UISetup = 5
    }

    public enum ext_DisconnectMode
    {
        ext_dm_HostShutdown = 0,
        ext_dm_UserClosed = 1,
        ext_dm_UISetupComplete = 2,
        ext_dm_SolutionClosed = 3
    }

    /// <summary>The add-in contract Office calls on load and unload.</summary>
    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [TypeLibType(TypeLibTypeFlags.FDual | TypeLibTypeFlags.FDispatchable)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection(
            [In, MarshalAs(UnmanagedType.IDispatch)] object application,
            [In] ext_ConnectMode connectMode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object addInInst,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(2)]
        void OnDisconnection(
            [In] ext_DisconnectMode removeMode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(3)]
        void OnAddInsUpdate(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(4)]
        void OnStartupComplete(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(5)]
        void OnBeginShutdown(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    /// <summary>Office asks for the ribbon XML through this.</summary>
    [ComImport]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [TypeLibType(TypeLibTypeFlags.FDual | TypeLibTypeFlags.FDispatchable)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string ribbonID);
    }
}
