using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;

namespace FreeSlate.Pdf.Scripting;

[System.Runtime.Versioning.SupportedOSPlatform("windows")]
internal sealed class WorkerDirectory : IDisposable
{
    static readonly string[] Files =
    [
        "PdfScriptWorker.dll", "PdfScriptWorker.deps.json", "PdfScriptWorker.runtimeconfig.json",
        "Jint.dll", "Acornima.dll"
    ];

    [StructLayout(LayoutKind.Sequential)]
    struct SecurityAttributes
    {
        public uint Size;
        public nint Descriptor;
        public int Inherit;
    }

    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", ExactSpelling = true, CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CreateDirectoryW(string path, in SecurityAttributes attributes);

    internal string Location { get; }
    bool owned;

    internal static string LocalPath(string location)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(location);
        if (!Path.IsPathFullyQualified(location) || !Path.IsPathRooted(location) ||
            location.Length < 3 || location[1] != ':' || !char.IsAsciiLetter(location[0]) ||
            new DriveInfo(location[..3]).DriveType != DriveType.Fixed)
            throw new ArgumentException("Expected a trusted local worker directory.", nameof(location));
        return Path.GetFullPath(location);
    }

    internal unsafe WorkerDirectory(string trustedDirectory, SecurityIdentifier container)
    {
        string source = LocalPath(trustedDirectory);
        Location = Path.Combine(LocalPath(Path.GetTempPath()), "FreeSlate.Pdf.Script." + Guid.NewGuid().ToString("N"));
        // Install the DACL at creation. Never update existing binary or directory
        // permissions, even if an attacker pre-creates the randomly named path.
        var security = new DirectorySecurity();
        security.SetAccessRuleProtection(isProtected: true, preserveInheritance: false);
        using var owner = WindowsIdentity.GetCurrent();
        const InheritanceFlags inheritance = InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit;
        security.AddAccessRule(new FileSystemAccessRule(
            owner.User ?? throw new UnauthorizedAccessException(), FileSystemRights.FullControl, inheritance,
            PropagationFlags.None, AccessControlType.Allow));
        security.AddAccessRule(new FileSystemAccessRule(container, FileSystemRights.ReadAndExecute, inheritance,
            PropagationFlags.None, AccessControlType.Allow));
        fixed (byte* descriptor = security.GetSecurityDescriptorBinaryForm())
        {
            var attributes = new SecurityAttributes { Size = (uint)sizeof(SecurityAttributes), Descriptor = (nint)descriptor };
            ScriptBoundary.Require(CreateDirectoryW(Location, in attributes), "Create isolated PDF worker directory");
        }
        owned = true;
        try
        {
            foreach (var file in Files)
            {
                string path = Path.Combine(source, file);
                if (File.GetAttributes(path).HasFlag(FileAttributes.ReparsePoint))
                    throw new InvalidDataException("A linked worker binary is not permitted.");
                using var input = File.OpenRead(path);
                if (input.Length is <= 0 or > 16 * 1024 * 1024)
                    throw new InvalidDataException("Invalid worker binary size.");
                using var output = File.Open(Path.Combine(Location, file), FileMode.CreateNew, FileAccess.Write, FileShare.None);
                input.CopyTo(output);
            }
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    public void Dispose()
    {
        if (!owned) return;
        // Remove only the staging files we know. Never recursively delete a path.
        foreach (var file in Files) File.Delete(Path.Combine(Location, file));
        Directory.Delete(Location);
        owned = false;
    }
}
