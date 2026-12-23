using System.Runtime.Versioning;

namespace XlsxCheck.Excel;

/// <summary>Work with an Excel of its own in a turn of <see cref="ExcelTurn"/>.</summary>
[SupportedOSPlatform("windows")]
public static class Turn
{
    /// <summary>Waits for the turn, does the work with a new Excel and gives the turn back; the work ends with what it returns.</summary>
    public static T With<T>(Func<ExcelSession, T> work, TimeSpan? limit = null)
    {
        using var turn = new ExcelTurn();
        if (!turn.WaitOne(TimeSpan.FromMinutes(20)))
            throw new TimeoutException("Other runs have held Excel for 20 minutes; try again.");
        using var excel = new ExcelSession { StepLimit = limit ?? TimeSpan.FromMinutes(5) };
        return excel.Step(() => work(excel));
    }
}
