using System.Runtime.InteropServices;
using System.Security.Principal;
using Microsoft.Win32.SafeHandles;

namespace RelaxExcel.Infrastructure.Windows.ExcelInterop;

public static class ExcelProcessIntegrity
{
    private const int TokenIntegrityLevel = 25;

    // A low-integrity apphost can start an equally restricted Excel instance.
    // Only report a known low/untrusted token. A failed query shouldn't block COM.
    public static bool IsLow()
    {
        using var identity = WindowsIdentity.GetCurrent(TokenAccessLevels.Query);
        var size = Marshal.SizeOf<nint>() * 2 + SecurityIdentifier.MaxBinaryLength;
        var buffer = Marshal.AllocHGlobal(size);
        try
        {
            if (!GetTokenInformation(identity.AccessToken, TokenIntegrityLevel, buffer, size, out _))
                return false;

            // TOKEN_MANDATORY_LABEL starts with SID_AND_ATTRIBUTES.Sid.
            var label = new SecurityIdentifier(Marshal.ReadIntPtr(buffer));
            return label.Value is "S-1-16-4096" or "S-1-16-0";
        }
        finally { Marshal.FreeHGlobal(buffer); }
    }

    [DllImport("advapi32.dll")]
    private static extern bool GetTokenInformation(SafeAccessTokenHandle token, int informationClass,
        nint information, int length, out int returnLength);
}
