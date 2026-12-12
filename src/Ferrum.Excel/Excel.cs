using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;

namespace Ferrum.Excel;

public delegate void ExcelBatchCallback(ExcelBatch batch);

public static class Excel
{
    private const int StatusOk = 0;
    private const int StatusEarlyExit = 1;
    private const int StatusCancelled = 2;
    private const int StatusCallbackException = 3;
    private const int StatusError = 4;
    private const int StatusPanic = 5;
    private const int StatusAbiMismatch = 6;
    private const uint AbiVersion = 1;

    private static readonly object AbiGate = new();
    private static int _abiChecked;

    static Excel()
    {
        NativeLibrary.SetDllImportResolver(typeof(Excel).Assembly, ResolveLibrary);
    }

    public static void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        ExcelBatchCallback onBatch) =>
        Scan(path, sheet, columns, filter: null, ExcelScanSettings.Default, onBatch, CancellationToken.None);

    public static void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        ExcelBatchCallback onBatch,
        CancellationToken cancellationToken) =>
        Scan(path, sheet, columns, filter: null, ExcelScanSettings.Default, onBatch, cancellationToken);

    public static void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        ExcelScanSettings settings,
        ExcelBatchCallback onBatch,
        CancellationToken cancellationToken = default) =>
        Scan(path, sheet, columns, filter: null, settings, onBatch, cancellationToken);

    public static void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        ExcelFilter filter,
        ExcelBatchCallback onBatch) =>
        Scan(path, sheet, columns, filter, ExcelScanSettings.Default, onBatch, CancellationToken.None);

    public static void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        ExcelFilter filter,
        ExcelBatchCallback onBatch,
        CancellationToken cancellationToken) =>
        Scan(path, sheet, columns, filter, ExcelScanSettings.Default, onBatch, cancellationToken);

    public static void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        ExcelFilter filter,
        ExcelScanSettings settings,
        ExcelBatchCallback onBatch,
        CancellationToken cancellationToken = default) =>
        Scan(path, sheet, columns, (ExcelFilter?)filter, settings, onBatch, cancellationToken);

    public static void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        ExcelFilter? filter,
        ExcelScanSettings settings,
        ExcelBatchCallback onBatch,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(columns);
        ArgumentNullException.ThrowIfNull(onBatch);
        if (settings.MaxRows <= 0)
            throw new ArgumentOutOfRangeException(nameof(settings), "MaxRows must be positive.");
        if (settings.MaxBytes <= 0)
            throw new ArgumentOutOfRangeException(nameof(settings), "MaxBytes must be positive.");
        if (nint.Size != 8)
            throw new PlatformNotSupportedException("Ferrum.Excel requires a 64-bit process.");

        var columnBytes = new byte[columns.Count][];
        var starts = new int[columns.Count];
        var total = 0;
        for (var index = 0; index < columns.Count; index++)
        {
            var name = columns[index] ?? throw new ArgumentNullException(nameof(columns));
            var bytes = Encoding.UTF8.GetBytes(name);
            columnBytes[index] = bytes;
            starts[index] = total;
            total = checked(total + bytes.Length);
        }

        var pathBytes = Encoding.UTF8.GetBytes(path);
        var sheetBytes = Encoding.UTF8.GetBytes(sheet);
        var names = total == 0 ? [0] : new byte[total];
        for (var index = 0; index < columnBytes.Length; index++)
            columnBytes[index].CopyTo(names, starts[index]);
        var filterBytes = filter is { } active ? Encoding.UTF8.GetBytes(active.Column) : null;

        var state = new ScanState(onBatch);
        var user = GCHandle.Alloc(state);
        FerrumCancelHandle? cancel = null;
        var registration = default(CancellationTokenRegistration);
        try
        {
            if (cancellationToken.CanBeCanceled)
            {
                var created = NativeMethods.ferrum_excel_cancel_create();
                if (created == nint.Zero)
                    throw new ExcelException(ExcelErrorCode.Io, 0, 0, "The native cancellation flag could not be created.");
                cancel = new FerrumCancelHandle(created);
                registration = cancellationToken.UnsafeRegister(static handle =>
                {
                    var native = (FerrumCancelHandle)handle!;
                    if (!native.IsClosed && !native.IsInvalid)
                        NativeMethods.ferrum_excel_cancel_signal(native.DangerousGetHandle());
                }, cancel);
            }

            unsafe
            {
                EnsureAbi();
                var spans = new FerrumByteSpan[columns.Count];
                var error = new byte[4096];
                fixed (byte* pathPtr = pathBytes)
                fixed (byte* sheetPtr = sheetBytes)
                fixed (byte* namePtr = names)
                fixed (byte* filterPtr = filterBytes)
                fixed (FerrumByteSpan* spanPtr = spans)
                fixed (byte* errorPtr = error)
                {
                    for (var index = 0; index < columnBytes.Length; index++)
                    {
                        spans[index] = new FerrumByteSpan
                        {
                            Ptr = namePtr + starts[index],
                            Len = (ulong)columnBytes[index].Length,
                        };
                    }

                    var request = new FerrumScanRequest
                    {
                        AbiVersion = AbiVersion,
                        StructSize = (uint)sizeof(FerrumScanRequest),
                        MaxRows = (uint)settings.MaxRows,
                        MaxBytes = (uint)settings.MaxBytes,
                        HasFilter = filter is null ? 0u : 1u,
                        PathPtr = pathPtr,
                        PathLen = (ulong)pathBytes.Length,
                        SheetPtr = sheetPtr,
                        SheetLen = (ulong)sheetBytes.Length,
                        ColumnsPtr = columns.Count == 0 ? null : spanPtr,
                        ColumnCount = (ulong)columns.Count,
                        FilterPtr = filterPtr,
                        FilterLen = filterBytes is null ? 0 : (ulong)filterBytes.Length,
                        FilterMin = filter?.Minimum ?? 0,
                        Callback = &OnNativeBatch,
                        UserData = GCHandle.ToIntPtr(user),
                        Cancel = cancel?.DangerousGetHandle() ?? nint.Zero,
                    };
                    var info = new FerrumErrorInfo();
                    var status = NativeMethods.ferrum_excel_scan(&request, errorPtr, (nuint)error.Length, &info);
                    Complete(status, state, error, info, cancellationToken);
                }
            }
        }
        finally
        {
            registration.Dispose();
            cancel?.Dispose();
            if (user.IsAllocated)
                user.Free();
        }
    }

    internal static unsafe FerrumAbiLayout ReadAbiLayout()
    {
        EnsureAbi();
        var layout = new FerrumAbiLayout();
        NativeMethods.ferrum_excel_abi_layout(&layout);
        return layout;
    }

    private static void Complete(
        int status,
        ScanState state,
        byte[] error,
        FerrumErrorInfo info,
        CancellationToken cancellationToken)
    {
        switch (status)
        {
            case StatusOk:
            case StatusEarlyExit:
                return;
            case StatusCancelled:
                throw new OperationCanceledException(cancellationToken);
            case StatusCallbackException:
                if (state.Exception is not null)
                    state.Exception.Throw();
                throw Failure(ExcelErrorCode.Callback, info, error, "The batch callback failed.");
            case StatusError:
                throw Failure((ExcelErrorCode)info.Code, info, error, "The scan failed.");
            case StatusPanic:
                throw Failure(ExcelErrorCode.Panic, info, error, "The native scanner panicked.");
            case StatusAbiMismatch:
                throw Failure(ExcelErrorCode.AbiMismatch, info, error, "The native library ABI does not match this build.");
            default:
                throw Failure(ExcelErrorCode.Io, info, error, $"The native scanner returned status {status}.");
        }
    }

    private static ExcelException Failure(ExcelErrorCode code, FerrumErrorInfo info, byte[] error, string fallback)
    {
        var length = (int)Math.Min(info.MessageLen, (uint)error.Length);
        var message = length > 0 ? Encoding.UTF8.GetString(error, 0, length) : fallback;
        var reported = info.Code == 0 ? code : (ExcelErrorCode)info.Code;
        return new ExcelException(reported, info.Row, info.Column, message);
    }

    private static unsafe void EnsureAbi()
    {
        if (Volatile.Read(ref _abiChecked) == 1)
            return;
        lock (AbiGate)
        {
            if (_abiChecked == 1)
                return;
            var version = NativeMethods.ferrum_excel_abi_version();
            if (version != AbiVersion)
                throw new ExcelException(ExcelErrorCode.AbiMismatch, 0, 0, $"Native ABI version {version} does not match {AbiVersion}.");

            var layout = new FerrumAbiLayout();
            NativeMethods.ferrum_excel_abi_layout(&layout);
            if (layout.AbiVersion != AbiVersion
                || layout.CellSize != (uint)sizeof(FerrumCell)
                || layout.CellAlign != 8
                || layout.CellOffInt != 0
                || layout.CellOffFloat != 8
                || layout.CellOffStrOff != 16
                || layout.CellOffStrLen != 20
                || layout.CellOffTy != 24
                || layout.CellOffBool != 25
                || layout.BatchSize != (uint)sizeof(FerrumBatchView)
                || layout.BatchOffSourceRows != 8
                || layout.BatchOffCells != 16
                || layout.BatchOffUtf8 != 24
                || layout.BatchOffUtf8Len != 32
                || layout.RequestSize != (uint)sizeof(FerrumScanRequest)
                || layout.ErrorSize != (uint)sizeof(FerrumErrorInfo)
                || layout.SpanSize != (uint)sizeof(FerrumByteSpan)
                || layout.PointerSize != (uint)nint.Size)
            {
                throw new ExcelException(
                    ExcelErrorCode.AbiMismatch,
                    0,
                    0,
                    $"Native layout cell={layout.CellSize} batch={layout.BatchSize} request={layout.RequestSize} does not match this build.");
            }

            Volatile.Write(ref _abiChecked, 1);
        }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvCdecl)])]
    private static unsafe int OnNativeBatch(FerrumBatchView* view, nint user)
    {
        var state = (ScanState)GCHandle.FromIntPtr(user).Target!;
        if (state.Exception is not null)
            return 2;
        try
        {
            var batch = new ExcelBatch(ref *view, state);
            state.Callback(batch);
            return state.StopRequested ? 1 : 0;
        }
        catch (Exception exception)
        {
            state.Exception = System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(exception);
            return 2;
        }
    }

    private static nint ResolveLibrary(string libraryName, Assembly assembly, DllImportSearchPath? searchPath)
    {
        if (!string.Equals(libraryName, NativeMethods.Library, StringComparison.Ordinal))
            return nint.Zero;

        var file = NativeFileName();
        var rid = RuntimeIdentifier();
        foreach (var directory in CandidateDirectories(assembly))
        {
            var direct = Path.Combine(directory, file);
            if (NativeLibrary.TryLoad(direct, out var handle))
                return handle;
            var runtime = Path.Combine(directory, "runtimes", rid, "native", file);
            if (NativeLibrary.TryLoad(runtime, out handle))
                return handle;
        }

        return nint.Zero;
    }

    private static IEnumerable<string> CandidateDirectories(Assembly assembly)
    {
        yield return AppContext.BaseDirectory;
        var location = assembly.Location;
        if (!string.IsNullOrEmpty(location))
        {
            var directory = Path.GetDirectoryName(location);
            if (!string.IsNullOrEmpty(directory))
                yield return directory;
        }
    }

    internal static string NativeFileName() =>
        OperatingSystem.IsWindows() ? "ferrum_excel.dll"
        : OperatingSystem.IsMacOS() ? "libferrum_excel.dylib"
        : "libferrum_excel.so";

    internal static string RuntimeIdentifier()
    {
        var os = OperatingSystem.IsWindows() ? "win"
            : OperatingSystem.IsMacOS() ? "osx"
            : OperatingSystem.IsLinux() ? "linux"
            : throw new PlatformNotSupportedException("Ferrum.Excel supports Windows, macOS, and Linux.");
        var arch = RuntimeInformation.OSArchitecture switch
        {
            Architecture.Arm64 => "arm64",
            Architecture.X64 => "x64",
            Architecture.Arm => "arm",
            Architecture.X86 => "x86",
            _ => throw new PlatformNotSupportedException(RuntimeInformation.OSArchitecture.ToString()),
        };
        return os + "-" + arch;
    }
}
