namespace XlsxCheck.Excel;

/// <summary>
/// A turn at Excel. All runs on this machine take turns, those of several working trees too: at most three have an Excel
/// of their own at the same time, which is what the machine carries without one slowing down the others.
/// </summary>
public sealed class ExcelTurn : IDisposable
{
    // The first is the only one that runs of older versions of this tool know.
    static readonly string[] Names = ["Local\\FreeSlate-XlsxCheck-Excel", "Local\\FreeSlate-XlsxCheck-Excel-2", "Local\\FreeSlate-XlsxCheck-Excel-3"];

    readonly Mutex[] seats = [.. Names.Select(n => new Mutex(false, n))];
    Mutex? taken;

    /// <summary>Waits for a turn; false when none came within the limit.</summary>
    public bool WaitOne(TimeSpan limit)
    {
        int index;
        try
        {
            // The later ones first: they are free of the older runs.
            for (index = seats.Length - 1; index > 0; index--)
            {
                if (Free(index))
                    break;
            }
            if (index == 0)
                index = WaitHandle.WaitAny(seats, limit);
        }
        catch (AbandonedMutexException e)
        {
            // A run that ended in the middle of its turn: the turn is ours, its Excel its own watchdog's.
            index = e.MutexIndex;
        }
        if (index == WaitHandle.WaitTimeout)
            return false;
        taken = seats[index];
        return true;
    }

    bool Free(int index)
    {
        try
        {
            return seats[index].WaitOne(0);
        }
        catch (AbandonedMutexException)
        {
            return true;
        }
    }

    /// <summary>Waits for a turn as long as it takes.</summary>
    public void WaitOne() => WaitOne(Timeout.InfiniteTimeSpan);

    /// <summary>Gives the turn to the next.</summary>
    public void Release()
    {
        taken?.ReleaseMutex();
        taken = null;
    }

    public void Dispose()
    {
        Release();
        foreach (var seat in seats)
            seat.Dispose();
    }
}
