namespace FreeSlate.Mashup;

/// <summary>
/// A value that is worked out the first time somebody asks for it, and kept, be it a value or an error. One that needs
/// itself to be worked out is an error.
/// </summary>
public abstract class MDelayed : MReference
{
    /// <summary>What came out: null before, <see cref="Working"/> meanwhile, then the value or the error.</summary>
    object? result;

    static readonly object Working = new();

    /// <summary>A value a piece of program gives when it is asked for.</summary>
    public static MReference Of(Func<MValue> work)
    {
        ArgumentNullException.ThrowIfNull(work);
        return new Given(work);
    }

    /// <summary>An error in the place of a value.</summary>
    internal static MReference Failed(MException error) => new Given(null) { result = error };

    public sealed override MValue Value => result is MValue value ? value : Now();

    /// <summary>Whether the value is there already.</summary>
    internal bool IsDone => result is MValue;

    MValue Now()
    {
        if (result is MException known)
            throw known;
        if (ReferenceEquals(result, Working))
            throw MException.Cyclic();
        result = Working;
        MException failure;
        try
        {
            var value = DeepStack.IsLow ? DeepStack.Go(Work, MException.TooDeep) : Work();
            result = value;
            Forget();
            return value;
        }
        catch (MException error)
        {
            result = failure = error;
        }
        catch (OutOfMemoryException)
        {
            result = failure = MException.NoMemory();
        }
        finally
        {
            // What ended otherwise, by a cancelled run for one, is as if it had not begun.
            if (ReferenceEquals(result, Working))
                result = null;
        }
        // Not from within the handler: what is thrown there keeps the stack it was thrown on, and an error that comes up
        // through thousands of values would need it all once more.
        Forget();
        throw failure;
    }

    /// <summary>Works the value out.</summary>
    protected abstract MValue Work();

    /// <summary>Lets go of what was needed for the work, once it is done.</summary>
    protected abstract void Forget();

    sealed class Given(Func<MValue>? work) : MDelayed
    {
        Func<MValue>? work = work;

        protected override MValue Work() => work!();

        protected override void Forget() => work = null;
    }
}
