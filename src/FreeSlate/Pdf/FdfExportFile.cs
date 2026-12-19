using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace FreeSlate;

public sealed partial class PdfFdfDocument
{
    /// <summary>Finder's four-byte type includes the trailing space.</summary>
    public static ReadOnlySpan<byte> MacFileTypeCode => "FDF "u8;

    // Darwin accepts FinderInfo as a 32-byte attribute. Only touch the
    // file descriptor we opened exclusively for this export.
    [DllImport("libc", EntryPoint = "fsetxattr", SetLastError = true)]
    static extern int SetAttribute(SafeFileHandle fd, string name, byte[] value, nuint size,
        uint position, int options);

    internal static void MarkFile(FileStream created)
    {
        if (!OperatingSystem.IsMacOS()) return;
        byte[] info = new byte[32];
        MacFileTypeCode.CopyTo(info);
        if (SetAttribute(created.SafeFileHandle, "com.apple.FinderInfo", info, (nuint)info.Length, 0, 0) != 0)
            throw new IOException("Unable to set the Mac FDF file type.",
                new System.ComponentModel.Win32Exception(Marshal.GetLastPInvokeError()));
    }
}

public sealed partial class PdfDocument
{
    /// <summary>Export a data-only FDF to a new .fdf file. On macOS,
    /// apply the Finder file type to the newly created file handle.</summary>
    public void WriteFdfFile(string path)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        if (!Path.GetExtension(path).Equals(PdfFdfDocument.FileExtension, StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Expected an FDF file extension.", nameof(path));
        using var data = new MemoryStream();
        WriteFdf(data);
        using var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        PdfFdfDocument.MarkFile(output);
        data.WriteTo(output);
    }
}
