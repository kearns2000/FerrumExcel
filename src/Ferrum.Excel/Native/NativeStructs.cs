using System.Runtime.InteropServices;

namespace Ferrum.Excel;

[StructLayout(LayoutKind.Explicit, Size = 32)]
internal struct FerrumCell
{
    [FieldOffset(0)] public long IntValue;
    [FieldOffset(8)] public double FloatValue;
    [FieldOffset(16)] public uint StrOffset;
    [FieldOffset(20)] public uint StrLen;
    [FieldOffset(24)] public byte Ty;
    [FieldOffset(25)] public byte BoolValue;
    [FieldOffset(26)] public ushort Reserved0;
    [FieldOffset(28)] public uint Reserved1;
}

[StructLayout(LayoutKind.Explicit, Size = 40)]
internal unsafe struct FerrumBatchView
{
    [FieldOffset(0)] public uint RowCount;
    [FieldOffset(4)] public uint ColumnCount;
    [FieldOffset(8)] public uint* SourceRows;
    [FieldOffset(16)] public FerrumCell* Cells;
    [FieldOffset(24)] public byte* Utf8;
    [FieldOffset(32)] public uint Utf8Len;
    [FieldOffset(36)] public uint Reserved;
}

[StructLayout(LayoutKind.Explicit, Size = 16)]
internal unsafe struct FerrumByteSpan
{
    [FieldOffset(0)] public byte* Ptr;
    [FieldOffset(8)] public ulong Len;
}

[StructLayout(LayoutKind.Explicit, Size = 16)]
internal struct FerrumErrorInfo
{
    [FieldOffset(0)] public int Code;
    [FieldOffset(4)] public uint Row;
    [FieldOffset(8)] public uint Column;
    [FieldOffset(12)] public uint MessageLen;
}

[StructLayout(LayoutKind.Explicit, Size = 120)]
internal unsafe struct FerrumScanRequest
{
    [FieldOffset(0)] public uint AbiVersion;
    [FieldOffset(4)] public uint StructSize;
    [FieldOffset(8)] public uint MaxRows;
    [FieldOffset(12)] public uint MaxBytes;
    [FieldOffset(16)] public uint HasFilter;
    [FieldOffset(20)] public uint Reserved0;
    [FieldOffset(24)] public byte* PathPtr;
    [FieldOffset(32)] public ulong PathLen;
    [FieldOffset(40)] public byte* SheetPtr;
    [FieldOffset(48)] public ulong SheetLen;
    [FieldOffset(56)] public FerrumByteSpan* ColumnsPtr;
    [FieldOffset(64)] public ulong ColumnCount;
    [FieldOffset(72)] public byte* FilterPtr;
    [FieldOffset(80)] public ulong FilterLen;
    [FieldOffset(88)] public long FilterMin;
    [FieldOffset(96)] public delegate* unmanaged[Cdecl]<FerrumBatchView*, nint, int> Callback;
    [FieldOffset(104)] public nint UserData;
    [FieldOffset(112)] public nint Cancel;
}

[StructLayout(LayoutKind.Sequential)]
internal struct FerrumAbiLayout
{
    public uint AbiVersion;
    public uint CellSize;
    public uint CellAlign;
    public uint CellOffInt;
    public uint CellOffFloat;
    public uint CellOffStrOff;
    public uint CellOffStrLen;
    public uint CellOffTy;
    public uint CellOffBool;
    public uint BatchSize;
    public uint BatchOffSourceRows;
    public uint BatchOffCells;
    public uint BatchOffUtf8;
    public uint BatchOffUtf8Len;
    public uint RequestSize;
    public uint ErrorSize;
    public uint SpanSize;
    public uint PointerSize;
}
