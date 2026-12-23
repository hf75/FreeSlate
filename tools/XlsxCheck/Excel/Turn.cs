using System.Runtime.Versioning;

namespace XlsxCheck.Excel;

/// <summary>One Excel at a time on this machine: sessions of several working trees ask in turn.</summary>
[SupportedOSPlatform("windows")]
public static class Turn
{
    /// <summary>Waits for the turn, does the work with a new Excel and gives the turn back; the work ends with what it returns.</summary>
    public static T With<T>(Func<ExcelSession, T> work, TimeSpan? limit = null)
    {
        using var turn = new Mutex(false, "Local\\FreeSlate-XlsxCheck-Excel");
        try
        {
            if (!turn.WaitOne(TimeSpan.FromMinutes(20)))
                throw new TimeoutException("Another run has held Excel for 20 minutes; try again.");
        }
        catch (AbandonedMutexException)
        {
        }
        try
        {
            using var excel = new ExcelSession { StepLimit = limit ?? TimeSpan.FromMinutes(5) };
            return excel.Step(() => work(excel));
        }
        finally
        {
            turn.ReleaseMutex();
        }
    }
}
