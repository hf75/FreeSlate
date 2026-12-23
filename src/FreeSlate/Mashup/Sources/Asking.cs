namespace FreeSlate.Mashup;

/// <summary>What the host is asked for, and how what it throws comes to the formula.</summary>
static class Asking
{
    /// <summary>
    /// Asks the host. That something is not there, may not be read or did not work is an error of the formula, which can go on
    /// from it; anything else the host throws ends the run.
    /// </summary>
    /// <param name="call">The call of the function that reads.</param>
    /// <param name="detail">What errors have as their detail: the path, the address.</param>
    /// <param name="ask">What is asked.</param>
    public static T Ask<T>(this Call call, MValue detail, Func<IMashupHost, T> ask)
    {
        call.Engine.Cancellation.ThrowIfCancellationRequested();
        try
        {
            return ask(call.Engine.Host);
        }
        catch (Exception error) when (error is FileNotFoundException or DirectoryNotFoundException)
        {
            throw new MException("DataSource.NotFound", error.Message, detail);
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException or HttpRequestException or TimeoutException or System.Security.SecurityException)
        {
            throw new MException("DataSource.Error", error.Message, detail);
        }
    }
}
