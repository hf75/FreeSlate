using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Security.Principal;
using Microsoft.Win32.SafeHandles;

namespace FreeSlate.Pdf.Scripting;

/// <summary>Shared by the broker and worker. The broker verifies the suspended
/// token. The worker verifies its own restrictions before reading the pipe.</summary>
[SupportedOSPlatform("windows")]
internal static class ScriptBoundary
{
    internal const uint Limits = 0x2000 | 0x400 | 0x100 | 0x8 | 0x2;
    const uint AllUiRestrictions = 0xff;
    const long CpuTime = 3 * TimeSpan.TicksPerSecond;
    const int Memory = 256 * 1024 * 1024;
    const int ExtendedLimitInformation = 9, BasicUiRestrictions = 4;
    const int IsAppContainer = 29, Capabilities = 30, AppContainerSid = 31, IntegrityLevel = 25;

    [StructLayout(LayoutKind.Sequential)]
    struct JobLimits
    {
        public long ProcessTime, JobTime;
        public uint Flags;
        public nuint MinimumWorkingSet, MaximumWorkingSet;
        public uint ActiveProcesses;
        public nuint Affinity;
        public uint PriorityClass, SchedulingClass;
    }

    [StructLayout(LayoutKind.Sequential)]
    struct ExtendedLimits
    {
        public JobLimits Basic;
        public ulong ReadOps, WriteOps, OtherOps, ReadBytes, WriteBytes, OtherBytes;
        public nuint ProcessMemory, JobMemory, PeakProcessMemory, PeakJobMemory;
    }

    // Only Windows x64 is supported. DLL lookup is restricted to System32.
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern SafeFileHandle CreateJobObjectW(nint attributes, nint name);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool GetProcessMitigationPolicy(nint process, int policy, out uint flags, nuint length);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool SetInformationJobObject(SafeFileHandle job, int kind, ref ExtendedLimits value, int size);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool SetInformationJobObject(SafeFileHandle job, int kind, ref uint value, int size);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool QueryInformationJobObject(nint job, int kind, out ExtendedLimits value, int size, nint count);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("kernel32", SetLastError = true)]
    static extern bool QueryInformationJobObject(nint job, int kind, out uint value, int size, nint count);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("advapi32", SetLastError = true)]
    static extern bool OpenProcessToken(nint process, uint access, out SafeAccessTokenHandle token);
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    [DllImport("advapi32", SetLastError = true)]
    static extern bool GetTokenInformation(SafeAccessTokenHandle token, int kind, nint data, int length, out int size);

    internal static void Require(bool success, string operation)
    {
        if (!success) throw new Win32Exception(Marshal.GetLastPInvokeError(), operation);
    }

    internal static void CheckPlatform()
    {
        if (!OperatingSystem.IsWindowsVersionAtLeast(10, 0, 19041) ||
            RuntimeInformation.ProcessArchitecture != Architecture.X64)
            throw new PlatformNotSupportedException("PDF script isolation requires Windows 10 2004 or later on x64.");
    }

    internal static SafeFileHandle CreateJob()
    {
        var job = CreateJobObjectW(0, 0);
        try
        {
            Require(!job.IsInvalid, "CreateJobObject");
            var limits = new ExtendedLimits
            {
                Basic = new JobLimits { Flags = Limits, ProcessTime = CpuTime, ActiveProcesses = 1 },
                ProcessMemory = Memory
            };
            uint ui = AllUiRestrictions;
            Require(SetInformationJobObject(job, ExtendedLimitInformation, ref limits, Marshal.SizeOf<ExtendedLimits>()),
                "SetInformationJobObject(Limits)");
            Require(SetInformationJobObject(job, BasicUiRestrictions, ref ui, sizeof(uint)),
                "SetInformationJobObject(UI)");
            return job;
        }
        catch
        {
            job.Dispose();
            throw;
        }
    }

    internal static void VerifyToken(nint process, SecurityIdentifier? expected)
    {
        Require(OpenProcessToken(process, 8, out var token), "OpenProcessToken");
        using (token)
        {
            const int length = 4096;
            var data = Marshal.AllocHGlobal(length);
            try
            {
                nint Read(int kind)
                {
                    Require(GetTokenInformation(token, kind, data, length, out var returned), "GetTokenInformation");
                    if (returned < sizeof(int)) throw new UnauthorizedAccessException("Missing token data.");
                    return data;
                }
                if (Marshal.ReadInt32(Read(IsAppContainer)) != 1 || Marshal.ReadInt32(Read(Capabilities)) != 0 ||
                    new SecurityIdentifier(Marshal.ReadIntPtr(Read(IntegrityLevel))).Value != "S-1-16-4096" ||
                    expected != null && !expected.Equals(new SecurityIdentifier(Marshal.ReadIntPtr(Read(AppContainerSid)))))
                    throw new UnauthorizedAccessException("The PDF worker token does not meet the isolation policy.");
            }
            finally { Marshal.FreeHGlobal(data); }
        }
    }

    internal static void VerifyWorker()
    {
        CheckPlatform();
        VerifyToken(-1, null);
        const int extensions = 6, images = 10, children = 13;
        Require(GetProcessMitigationPolicy(-1, extensions, out uint extensionPolicy, sizeof(uint)), "Verify extensions");
        Require(GetProcessMitigationPolicy(-1, images, out uint imagePolicy, sizeof(uint)), "Verify image policy");
        Require(GetProcessMitigationPolicy(-1, children, out uint childPolicy, sizeof(uint)), "Verify child policy");
        if ((extensionPolicy & imagePolicy & childPolicy & 1) == 0) throw new UnauthorizedAccessException("Missing process mitigation.");
        Require(QueryInformationJobObject(0, ExtendedLimitInformation, out ExtendedLimits limits,
            Marshal.SizeOf<ExtendedLimits>(), 0), "QueryInformationJobObject(Limits)");
        Require(QueryInformationJobObject(0, BasicUiRestrictions, out uint ui, sizeof(uint), 0),
            "QueryInformationJobObject(UI)");
        if ((limits.Basic.Flags & Limits) != Limits || limits.Basic.ProcessTime != CpuTime ||
            limits.Basic.ActiveProcesses != 1 || limits.ProcessMemory != Memory || ui != AllUiRestrictions)
            throw new UnauthorizedAccessException("The PDF worker job does not meet the isolation policy.");
    }
}
