using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace XlsxCheck.Excel;

/// <summary>
/// Ends a program when this one ends, however that comes about: a check that is stopped from outside leaves no Excel behind. The
/// program belongs to a job of Windows that ends what it holds when its last handle is closed.
/// </summary>
[SupportedOSPlatform("windows")]
sealed class ProcessLeash : IDisposable
{
    const int ExtendedLimits = 9;
    const uint EndWithTheJob = 0x2000;

    readonly nint job;

    public ProcessLeash(Process process)
    {
        job = CreateJobObjectW(0, 0);
        if (job != 0)
            Limit(EndWithTheJob);
        try
        {
            IsHeld = job != 0 && AssignProcessToJobObject(job, process.Handle);
        }
        catch (Exception e) when (e is InvalidOperationException or System.ComponentModel.Win32Exception)
        {
            // It is gone already, or not ours to hold.
        }
    }

    public bool IsHeld { get; }

    /// <summary>Lets the program go on by itself when this one ends.</summary>
    public void LetGo() => Limit(0);

    public void Dispose()
    {
        if (job != 0)
            CloseHandle(job);
    }

    void Limit(uint flags)
    {
        var limits = new Limits { Flags = flags };
        SetInformationJobObject(job, ExtendedLimits, ref limits, Marshal.SizeOf<Limits>());
    }

    /// <summary>JOBOBJECT_EXTENDED_LIMIT_INFORMATION, of which only the flags are used.</summary>
    [StructLayout(LayoutKind.Sequential)]
    struct Limits
    {
        public long ProcessTime, JobTime;
        public uint Flags;
        public nuint SmallestSet, LargestSet;
        public uint MostProcesses;
        public nuint Affinity;
        public uint Priority, Scheduling;
        public ulong Reads, Writes, Others, ReadBytes, WrittenBytes, OtherBytes;
        public nuint ProcessMemory, JobMemory, PeakProcessMemory, PeakJobMemory;
    }

    [DllImport("kernel32.dll")]
    static extern nint CreateJobObjectW(nint attributes, nint name);

    [DllImport("kernel32.dll")]
    static extern bool SetInformationJobObject(nint job, int kind, ref Limits limits, int length);

    [DllImport("kernel32.dll")]
    static extern bool AssignProcessToJobObject(nint job, nint process);

    [DllImport("kernel32.dll")]
    static extern bool CloseHandle(nint handle);
}
