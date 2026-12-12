using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace Ferrum.Excel;

internal static partial class NativeMethods
{
    internal const string Library = "ferrum_excel";

    [LibraryImport(Library)]
    [UnmanagedCallConv(CallConvs = [typeof(CallConvCdecl)])]
    internal static partial uint ferrum_excel_abi_version();

    [LibraryImport(Library)]
    [UnmanagedCallConv(CallConvs = [typeof(CallConvCdecl)])]
    internal static unsafe partial void ferrum_excel_abi_layout(FerrumAbiLayout* layout);

    [LibraryImport(Library)]
    [UnmanagedCallConv(CallConvs = [typeof(CallConvCdecl)])]
    internal static partial nint ferrum_excel_cancel_create();

    [LibraryImport(Library)]
    [UnmanagedCallConv(CallConvs = [typeof(CallConvCdecl)])]
    internal static partial void ferrum_excel_cancel_signal(nint cancel);

    [LibraryImport(Library)]
    [UnmanagedCallConv(CallConvs = [typeof(CallConvCdecl)])]
    internal static partial void ferrum_excel_cancel_destroy(nint cancel);

    [LibraryImport(Library)]
    [UnmanagedCallConv(CallConvs = [typeof(CallConvCdecl)])]
    internal static unsafe partial int ferrum_excel_scan(
        FerrumScanRequest* request,
        byte* errBuf,
        nuint errBufLen,
        FerrumErrorInfo* errInfo);
}
