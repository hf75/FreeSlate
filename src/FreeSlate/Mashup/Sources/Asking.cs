using System.Security.Cryptography;
using System.Text;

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
    /// <param name="key">What makes it the same question in this run, which is asked once; null for one that has no words for it, which is asked each time.</param>
    /// <param name="ask">What is asked.</param>
    /// <param name="anew">Whether an answer from before is not to be used.</param>
    /// <param name="isGood">Whether an answer is one that others may have who ask for the same; all are where null.</param>
    /// <param name="length">How many bytes an answer holds.</param>
    public static T Ask<T>(this Call call, MValue detail, string? key, Func<IMashupHost, CancellationToken, ValueTask<T>> ask, bool anew = false, Func<T, bool>? isGood = null, Func<T, long>? length = null)
    {
        var (engine, cancel) = (call.Engine, call.Engine.Cancellation);
        return Asked(cancel, detail, () => engine.Answers.Of(key ?? call.Function, anew || key == null, () => ask(engine.Host, cancel), cancel, isGood, length));
    }

    /// <summary>Asks the host for something it has at hand.</summary>
    public static T Ask<T>(this Call call, MValue detail, Func<IMashupHost, T> ask) => Asked(call.Engine.Cancellation, detail, () => ask(call.Engine.Host));

    static T Asked<T>(CancellationToken cancel, MValue detail, Func<T> ask)
    {
        cancel.ThrowIfCancellationRequested();
        try
        {
            return ask();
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
    /// What a function is called with, as a text that is the same for the same values; null where one of them has none, as a
    /// table or a function: nobody can tell then whether it is the same another time.
    /// </summary>
    public static string? Key(string function, params ReadOnlySpan<MValue> values)
    {
        var key = new StringBuilder(function);
        foreach (var value in values)
        {
            if (!Write(key.Append('\n'), value, 0))
                return null;
        }
        return key.ToString();
    }

    static bool Write(StringBuilder to, MValue value, int depth)
    {
        const int deepest = 8, longest = 10_000;
        if (depth > deepest)
            return false;
        switch (value)
        {
            case MText text:
                to.Append(text.Text.Length).Append(':').Append(text.Text);
                return true;
            case MBinary binary:
                to.Append('#').Append(Convert.ToHexString(SHA256.HashData(binary.Bytes)));
                return true;
            case MList list:
                if (!list.TryCount(out var count) || count > longest)
                    return false;
                to.Append('{');
                foreach (var item in list.Values)
                {
                    if (!Write(to, item, depth + 1))
                        return false;
                    to.Append(',');
                }
                to.Append('}');
                return true;
            case MRecord record:
                to.Append('[');
                for (var i = 0; i < record.Count; i++)
                {
                    to.Append(record.Names[i].Length).Append(':').Append(record.Names[i]).Append('=');
                    if (!Write(to, record[i].Value, depth + 1))
                        return false;
                    to.Append(',');
                }
                to.Append(']');
                return true;
            case MTable or MFunction or MType:
                return false;
            default:
                to.Append(MWriter.Constant(value));
                return true;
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
