using System.Runtime.InteropServices;

namespace RelaxExcel.Infrastructure.Windows.ExcelInterop;

internal static class ComObject
{
    internal static void Release(object? value)
    {
        if (value is not null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
    }

    internal static bool IsPicture(dynamic shape) => (int)shape.Type is 11 or 13;
}
