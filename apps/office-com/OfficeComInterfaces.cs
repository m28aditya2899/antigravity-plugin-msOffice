using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly: AssemblyTitle("AntigravityOfficeComAddin")]
[assembly: AssemblyDescription("Native Office COM Add-in and WebView2 Host for Antigravity for Microsoft Office")]
[assembly: AssemblyProduct("Antigravity for Office")]
[assembly: AssemblyCompany("Antigravity Office")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]
[assembly: ComVisible(false)]

namespace AntigravityOfficeCom
{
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

    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection(
            [In, MarshalAs(UnmanagedType.IDispatch)] object Application,
            [In] ext_ConnectMode ConnectMode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(2)]
        void OnDisconnection(
            [In] ext_DisconnectMode RemoveMode,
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

    [ComImport]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string RibbonID);
    }

    [ComImport]
    [Guid("000C0395-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonControl
    {
        [DispId(1)]
        string Id { [return: MarshalAs(UnmanagedType.BStr)] get; }

        [DispId(2)]
        object Context { [return: MarshalAs(UnmanagedType.IDispatch)] get; }

        [DispId(3)]
        string Tag { [return: MarshalAs(UnmanagedType.BStr)] get; }
    }

    [ComImport]
    [Guid("000C033E-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)]
        void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.Interface)] ICTPFactory CTPFactoryInst);
    }

    [ComImport]
    [Guid("000C033D-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface ICTPFactory
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.Interface)]
        _CustomTaskPane CreateCTP(
            [In, MarshalAs(UnmanagedType.BStr)] string CTPAxID,
            [In, MarshalAs(UnmanagedType.BStr)] string CTPTitle,
            [In, Optional, MarshalAs(UnmanagedType.Struct)] object CTPParentWindow);
    }

    [ComImport]
    [Guid("000C033B-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface _CustomTaskPane
    {
        [DispId(0)]
        string Title { [return: MarshalAs(UnmanagedType.BStr)] get; }

        [DispId(1)]
        object Application { [return: MarshalAs(UnmanagedType.IDispatch)] get; }

        [DispId(2)]
        object Window { [return: MarshalAs(UnmanagedType.IDispatch)] get; }

        [DispId(3)]
        bool Visible { get; set; }

        [DispId(4)]
        object ContentControl { [return: MarshalAs(UnmanagedType.IDispatch)] get; }

        [DispId(5)]
        int Height { get; set; }

        [DispId(6)]
        int Width { get; set; }

        [DispId(7)]
        int DockPosition { get; set; }

        [DispId(8)]
        int DockPositionRestrict { get; set; }

        [DispId(9)]
        void Delete();
    }

    internal sealed class RibbonIconConverter : AxHost
    {
        private RibbonIconConverter() : base("59EE46BA-677D-4d20-BF10-8D8067CB8B33")
        {
        }

        public static object BitmapToIPictureDisp(Image image)
        {
            if (image == null)
            {
                return null;
            }
            return GetIPictureDispFromPicture(image);
        }
    }
}
