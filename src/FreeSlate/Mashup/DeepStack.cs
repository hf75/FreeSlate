using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;

namespace FreeSlate.Mashup;

/// <summary>
/// Room for work that calls itself deeply: formulas nested in formulas, functions that call themselves. Where the stack of
/// the thread runs out, the work goes on with that of another thread, while this one waits; where there are no other
/// threads (a browser), or after too many of them, it ends with an error. The process survives either way.
/// </summary>
static class DeepStack
{
    /// <summary>What each further thread is given. Systems set only so much memory aside as is used.</summary>
    const int Size = 16 << 20;

    /// <summary>How many threads one piece of work may go through.</summary>
    const int MostThreads = 2;

    [ThreadStatic]
    static int threads;

    /// <summary>Whether the work goes on in another thread than it began in.</summary>
    public static bool IsElsewhere => threads > 0;

    /// <summary>Whether so little of the stack is left that the work should go on elsewhere.</summary>
    public static bool IsLow => !RuntimeHelpers.TryEnsureSufficientExecutionStack();

    /// <summary>Does the work with a new stack; throws what <paramref name="refusal"/> gives where there is none to be had.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static T Go<T>(Func<T> work, Func<Exception> refusal)
    {
        var before = threads;
        if (OperatingSystem.IsBrowser() || OperatingSystem.IsWasi() || before >= MostThreads)
            throw refusal();
        T result = default!;
        ExceptionDispatchInfo? failure = null;
        var thread = new Thread(() =>
        {
            threads = before + 1;
            try
            {
                result = work();
            }
            catch (Exception e)
            {
                failure = ExceptionDispatchInfo.Capture(e);
            }
        }, Size)
        { IsBackground = true, Name = "FreeSlate.Mashup" };
        try
        {
            thread.Start();
        }
        catch (Exception e) when (e is OutOfMemoryException or ThreadStartException)
        {
            throw refusal();
        }
        thread.Join();
        failure?.Throw();
        return result;
    }
}
