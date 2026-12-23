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

    /// <summary>
    /// The options of a call by the type its parameter has: a name that is none of them is an error, and so is a value of
    /// another kind (measured with Web.Contents). Null counts as left out.
    /// </summary>
    /// <param name="call">The call.</param>
    /// <param name="parameter">The parameter that takes them.</param>
    /// <param name="later">Names of options whose kinds are looked at when they are used.</param>
    public static MRecord Options(this Call call, int parameter, params ReadOnlySpan<string> later)
    {
        if (call[parameter] is not MRecord options)
            return MRecord.Empty;
        if (((MFunction)call.Self).Signature.Types[parameter].NonNullable is not MRecordType { IsOpen: false } known)
            return options;
        foreach (var name in options.Names)
        {
            var place = known.Names.IndexOf(name);
            if (place < 0)
                throw MException.Expression($"\"{name}\" is no option of {call.Function}; these are: {string.Join(", ", known.Names)}.");
            if (options.Option(name) is { } value && !later.Contains(name) && known.Fields[place].Type is var type && !type.Accepts(value))
                throw MException.NotOfType(value, type.NonNullable);
        }
        return options;
    }
}

/// <summary>What is read the first time somebody asks for it, and kept, be it a value or an error; what ended otherwise, by a cancelled run for one, is read again.</summary>
sealed class Once<T>(Func<T> read) where T : class
{
    T? found;
    MException? failed;

    public T Value
    {
        get
        {
            if (failed != null)
                throw failed;
            try
            {
                return found ??= read();
            }
            catch (MException error)
            {
                failed = error;
                throw;
            }
        }
    }
}
