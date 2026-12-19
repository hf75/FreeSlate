using System.ComponentModel;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Security.Principal;
using Microsoft.Win32.SafeHandles;
using static FreeSlate.Pdf.Scripting.ScriptBoundary;

namespace FreeSlate.Pdf.Scripting;

/// <summary>Start the trusted, fixed worker with a fresh zero-capability
/// AppContainer SID. The per-process profile is removed when the worker closes.</summary>
[System.Runtime.Versioning.SupportedOSPlatform("windows")]
internal sealed unsafe class WorkerProcess : IDisposable
{
    const uint CreateSuspended = 4, UnicodeEnvironment = 0x400, ExtendedStartup = 0x80000, DetachedProcess = 8;
    const nuint HandleList = 0x20002, Mitigation = 0x20007, AppContainer = 0x20009, ChildPolicy = 0x2000e;

    [StructLayout(LayoutKind.Sequential)]
    struct StartupInfoEx
    {
        public uint Size;
        public nint Reserved, Desktop, Title;
        public uint X, Y, XSize, YSize, XCount, YCount, Fill, Flags;
        public ushort Show, ReservedSize;
        public nint ReservedBytes, Input, Output, Error;
        public nint Attributes;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct SecurityCapabilities
    {
        public nint AppContainerSid, Capabilities;
        public uint Count, Reserved;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct ProcessInfo
    {
        public nint Process, Thread;
        public uint ProcessId, ThreadId;
    }

    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("userenv", ExactSpelling = true, CharSet = CharSet.Unicode)]
    static extern int CreateAppContainerProfile(string name, string display, string description, nint caps,
        uint count, out nint sid);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("userenv", ExactSpelling = true, CharSet = CharSet.Unicode)]
    static extern int DeleteAppContainerProfile(string name);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("userenv", ExactSpelling = true, CharSet = CharSet.Unicode)]
    static extern int GetAppContainerFolderPath(string sid, out nint path);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("advapi32")]
    static extern nint FreeSid(nint sid);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool InitializeProcThreadAttributeList(nint list, int count, uint flags, ref nuint bytes);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool UpdateProcThreadAttribute(nint list, uint flags, nuint attribute,
        void* value, nuint bytes, nint previous, nint size);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32")]
    static extern void DeleteProcThreadAttributeList(nint list);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", ExactSpelling = true, CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CreateProcessW(string file, char* command, nint processAttributes, nint threadAttributes,
        int inherit, uint flags, char* environment, string directory, ref StartupInfoEx startup, out ProcessInfo info);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool AssignProcessToJobObject(SafeFileHandle job, SafeProcessHandle process);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern uint ResumeThread(SafeWaitHandle thread);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool GetHandleInformation(nint handle, out uint flags);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool TerminateProcess(SafeProcessHandle process, uint code);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern uint WaitForSingleObject(SafeProcessHandle handle, uint timeout);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool GetExitCodeProcess(SafeProcessHandle process, out uint exit);

    readonly SafeFileHandle? job;
    readonly WorkerDirectory? stage;
    readonly SafeProcessHandle? process;
    readonly AnonymousPipeServerStream? input, output;
    readonly string profile;
    int disposed;

    internal string StagingPath => stage!.Location;
    internal string ProfilePath { get; }
    internal Stream Input => input!;
    internal Stream Output => output!;
    internal uint? ExitCode => process != null && !process.IsClosed && GetExitCodeProcess(process, out uint value)
        ? value : null;

    internal WorkerProcess(string trustedDirectory)
    {
        CheckPlatform();
        profile = "FreeSlate.Pdf.Script." + Guid.NewGuid().ToString("N");
        int status = CreateAppContainerProfile(profile, profile, "Isolated PDF script", 0, 0, out var sid);
        // Only S_OK transfers ownership. A name collision is a hard failure.
        if (status != 0) throw new COMException("Create PDF AppContainer profile", status);
        try
        {
            AppDomain.CurrentDomain.ProcessExit += OnProcessExit;
            if (sid == 0) throw new UnauthorizedAccessException("No AppContainer SID.");
            var id = new SecurityIdentifier(sid);
            stage = new WorkerDirectory(trustedDirectory, id);
            job = CreateJob();
            input = new AnonymousPipeServerStream(PipeDirection.Out, HandleInheritability.Inheritable);
            output = new AnonymousPipeServerStream(PipeDirection.In, HandleInheritability.Inheritable);
            Marshal.ThrowExceptionForHR(GetAppContainerFolderPath(id.Value, out nint path));
            string home;
            try { home = WorkerDirectory.LocalPath(Marshal.PtrToStringUni(path) ?? throw new InvalidDataException()); }
            finally { Marshal.FreeCoTaskMem(path); }
            home = Path.TrimEndingDirectorySeparator(home);
            if (!string.Equals(Path.GetFileName(home), profile, StringComparison.OrdinalIgnoreCase) &&
                !(string.Equals(Path.GetFileName(home), "AC", StringComparison.OrdinalIgnoreCase) &&
                  string.Equals(Path.GetFileName(Path.GetDirectoryName(home)), profile, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException("Unexpected AppContainer folder.");
            ProfilePath = string.Equals(Path.GetFileName(home), "AC", StringComparison.OrdinalIgnoreCase)
                ? Path.GetDirectoryName(home)! : home;
            var info = StartSuspended(sid, home);
            process = new SafeProcessHandle(info.Process, true);
            using var primary = new SafeWaitHandle(info.Thread, true);
            input.DisposeLocalCopyOfClientHandle();
            output.DisposeLocalCopyOfClientHandle();
            Require(AssignProcessToJobObject(job, process), "Assign PDF worker to job");
            VerifyToken(info.Process, id);
            Require(ResumeThread(primary) == 1, "Resume PDF worker");
        }
        catch
        {
            Dispose();
            throw;
        }
        finally { if (sid != 0) FreeSid(sid); }
    }

    ProcessInfo StartSuspended(nint sid, string home)
    {
        const int count = 4;
        nuint bytes = 0;
        if (InitializeProcThreadAttributeList(0, count, 0, ref bytes) ||
            Marshal.GetLastPInvokeError() != 122 || bytes == 0 || bytes > 65536)
            throw new Win32Exception("Unexpected thread attribute list size.");
        nint list = Marshal.AllocHGlobal((int)bytes);
        bool initialized = false;
        try
        {
            Require(InitializeProcThreadAttributeList(list, count, 0, ref bytes), "Initialize process attributes");
            initialized = true;
            SecurityCapabilities caps = new() { AppContainerSid = sid };
            nint* handles = stackalloc nint[2]
            {
                input!.ClientSafePipeHandle.DangerousGetHandle(), output!.ClientSafePipeHandle.DangerousGetHandle()
            };
            for (int i = 0; i < 2; i++)
            {
                Require(GetHandleInformation(handles[i], out uint flags), "Check inherited pipe");
                if ((flags & 1) == 0) throw new InvalidOperationException("The pipe is not inheritable.");
            }
            uint childPolicy = 1; // PROCESS_CREATION_CHILD_PROCESS_RESTRICTED
            // Disable legacy extension points and loading remote executable images.
            ulong mitigation = (1UL << 32) | (1UL << 52);
            Require(UpdateProcThreadAttribute(list, 0, Mitigation, &mitigation, sizeof(ulong), 0, 0),
                "Restrict native images");
            Require(UpdateProcThreadAttribute(list, 0, AppContainer, &caps, (nuint)sizeof(SecurityCapabilities), 0, 0),
                "Set AppContainer");
            Require(UpdateProcThreadAttribute(list, 0, HandleList, handles, 2 * (nuint)sizeof(nint), 0, 0),
                "Restrict inherited handles");
            Require(UpdateProcThreadAttribute(list, 0, ChildPolicy, &childPolicy, sizeof(uint), 0, 0),
                "Disable child processes");
            var startup = new StartupInfoEx
            {
                Size = (uint)sizeof(StartupInfoEx), Flags = 0x100, Attributes = list,
                Input = handles[0], Output = handles[1], Error = handles[1]
            };
            // Use the host's .NET installation. Never consult PATH or let the
            // document choose an executable, command line or working directory.
            var runtime = WorkerDirectory.LocalPath(RuntimeEnvironment.GetRuntimeDirectory());
            string dotnet = Path.GetFullPath(Path.Combine(runtime, "..", "..", "..", "dotnet.exe"));
            if (!File.Exists(dotnet)) throw new FileNotFoundException("Missing installed .NET host.");
            var worker = Path.Combine(stage!.Location, "PdfScriptWorker.dll");
            var command = $"\"{dotnet}\" \"{worker}\"\0".ToCharArray();
            string windows = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            string temp = Path.Combine(home, "Temp");
            string environment = $"APPDATA={home}\0DOTNET_EnableDiagnostics=0\0DOTNET_MULTILEVEL_LOOKUP=0\0" +
                "DOTNET_NOLOGO=1\0DOTNET_PROCESSOR_COUNT=1\0DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1\0" +
                $"LOCALAPPDATA={local}\0SystemRoot={windows}\0TEMP={temp}\0TMP={temp}\0USERPROFILE={home}\0windir={windows}\0\0";
            fixed (char* line = command, block = environment)
            {
                Require(CreateProcessW(dotnet, line, 0, 0, 1, CreateSuspended | DetachedProcess | ExtendedStartup |
                    UnicodeEnvironment, block, runtime, ref startup, out var info), "Start suspended PDF worker");
                return info;
            }
        }
        finally
        {
            if (initialized) DeleteProcThreadAttributeList(list);
            Marshal.FreeHGlobal(list);
        }
    }

    internal void Stop()
    {
        // Kill-on-close covers the assigned process. TerminateProcess is also
        // needed if assigning a suspended process to the job itself failed.
        job?.Dispose();
        if (process == null || process.IsClosed || WaitForSingleObject(process, 0) == 0) return;
        _ = TerminateProcess(process, 70);
        if (WaitForSingleObject(process, 2000) != 0)
            throw new TimeoutException("The PDF worker did not terminate.");
    }

    void OnProcessExit(object? sender, EventArgs args)
    {
        try { Dispose(); }
        catch (Exception error) { Console.Error.WriteLine($"PDF worker cleanup failed for {profile} ({error.HResult:X8})."); }
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref disposed, 1) != 0) return;
        AppDomain.CurrentDomain.ProcessExit -= OnProcessExit;
        var errors = new List<Exception>();
        void Cleanup(Action action)
        {
            try { action(); }
            catch (Exception error) { errors.Add(error); }
        }
        Cleanup(Stop);
        if (process != null) Cleanup(process.Dispose);
        if (input != null) Cleanup(input.Dispose);
        if (output != null) Cleanup(output.Dispose);
        if (stage != null) Cleanup(stage.Dispose);
        int status = DeleteAppContainerProfile(profile);
        if (status != 0) errors.Add(new COMException("Remove PDF AppContainer profile", status));
        if (errors.Count != 0)
            throw new AggregateException($"PDF worker cleanup failed for {profile}.", errors);
    }
}
