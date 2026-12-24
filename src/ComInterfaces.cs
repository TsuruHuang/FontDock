using System.Runtime.InteropServices;

[assembly: ComVisible(false)]
[assembly: System.Reflection.AssemblyVersion("1.2.1.0")]
[assembly: System.Reflection.AssemblyFileVersion("1.2.1.0")]
[assembly: System.Reflection.AssemblyTitle("FontDock")]

namespace FontDock
{
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, [In] int mode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object instance,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref System.Array custom);
        [DispId(2)]
        void OnDisconnection([In] int mode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref System.Array custom);
        [DispId(3)]
        void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref System.Array custom);
        [DispId(4)]
        void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref System.Array custom);
        [DispId(5)]
        void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref System.Array custom);
    }

    [ComImport, Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComImport, Guid("000C0395-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonControl
    {
        [DispId(1)] string Id { [return: MarshalAs(UnmanagedType.BStr)] get; }
        [DispId(2)] object Context { [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        [DispId(3)] string Tag { [return: MarshalAs(UnmanagedType.BStr)] get; }
    }

    [ComVisible(true), Guid("2A7B4CC6-BCF1-4766-8D66-EFD500CF8EC5")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCallbacks
    {
        [DispId(1)] string GetFavorites(IRibbonControl control);
        [DispId(2)] void ApplyFavorite(IRibbonControl control);
        [DispId(3)] void ManageFavorites(IRibbonControl control);
        [DispId(4)] void ApplyPreferred(IRibbonControl control);
        [DispId(5)] void ManagePreferences(IRibbonControl control);
        [DispId(6)] void SaveCurrent(IRibbonControl control);
        [DispId(7)] void ExportSettings(IRibbonControl control);
        [DispId(8)] void ImportSettings(IRibbonControl control);
        [DispId(9)] void RestoreSettings(IRibbonControl control);
        [DispId(10)] string GetPreferredTip(IRibbonControl control);
        [DispId(11)] [return: MarshalAs(UnmanagedType.IDispatch)] object GetFavoriteImage(IRibbonControl control);
        [DispId(12)] void RibbonLoaded([MarshalAs(UnmanagedType.IDispatch)] object ribbon);
        [DispId(13)] void OpenGitHub(IRibbonControl control);
    }
}
