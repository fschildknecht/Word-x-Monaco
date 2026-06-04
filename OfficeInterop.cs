using System;
using System.Runtime.InteropServices;

namespace WordxMonaco
{
    // ---------------------------------------------------------------------
    // Manual COM interop definitions.
    // We deliberately avoid the Extensibility.dll / Office PIAs so the add-in
    // has no dependency on installed Primary Interop Assemblies. NetOffice
    // provides the Word object model; the *connection* interfaces below are
    // declared by hand.
    // ---------------------------------------------------------------------

    public enum ext_ConnectMode
    {
        ext_cm_AfterStartup = 0,
        ext_cm_Startup = 1,
        ext_cm_External = 2,
        ext_cm_CommandLine = 3
    }

    public enum ext_DisconnectMode
    {
        ext_dm_HostShutdown = 0,
        ext_dm_UserClosed = 1
    }

    /// <summary>
    /// IDTExtensibility2 — implemented by every COM add-in. Office calls these
    /// members through IDispatch (hence the explicit DispIds).
    /// </summary>
    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection(
            [MarshalAs(UnmanagedType.IDispatch)] object Application,
            ext_ConnectMode ConnectMode,
            [MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
            ref Array custom);

        [DispId(2)]
        void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom);

        [DispId(3)]
        void OnAddInsUpdate(ref Array custom);

        [DispId(4)]
        void OnStartupComplete(ref Array custom);

        [DispId(5)]
        void OnBeginShutdown(ref Array custom);
    }

    /// <summary>
    /// ICustomTaskPaneConsumer — Office hands us an ICTPFactory through this so
    /// we can create custom task panes.
    /// </summary>
    [ComImport]
    [Guid("000C033C-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)]
        void CTPFactoryAvailable(
            [MarshalAs(UnmanagedType.Interface)] ICTPFactory CTPFactoryInst);
    }

    /// <summary>
    /// ICTPFactory — implemented by Office. We call CreateCTP to spawn a pane
    /// that hosts our ActiveX UserControl (identified by its ProgID).
    /// </summary>
    [ComImport]
    [Guid("000C0334-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICTPFactory
    {
        [return: MarshalAs(UnmanagedType.IDispatch)]
        object CreateCTP(
            [MarshalAs(UnmanagedType.BStr)] string CTPAxID,
            [MarshalAs(UnmanagedType.BStr)] string CTPTitle,
            [MarshalAs(UnmanagedType.Struct)] object CTPParentWindow);
    }
}
