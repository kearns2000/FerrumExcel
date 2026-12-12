using System.Runtime.InteropServices;

namespace Ferrum.Excel;

internal sealed class FerrumCancelHandle : SafeHandle
{
    public FerrumCancelHandle(nint handle)
        : base(nint.Zero, ownsHandle: true)
    {
        SetHandle(handle);
    }

    public override bool IsInvalid => handle == nint.Zero;

    protected override bool ReleaseHandle()
    {
        NativeMethods.ferrum_excel_cancel_destroy(handle);
        return true;
    }
}
