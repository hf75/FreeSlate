namespace FreeSlate.Mashup;

/// <summary>A function: one a formula defines, one of the library, or one a program adds.</summary>
public abstract class MFunction : MValue
{
    MMarks? marks;

    /// <summary>The parameters and the result as types.</summary>
    public abstract MFunctionType Signature { get; }

    /// <summary>Calls the function. The number of arguments and their kinds are checked; what is optional may be left out.</summary>
    public abstract MValue Invoke(params MValue[] arguments);

    /// <summary>What stands for the function where two are compared.</summary>
    internal virtual object Identity => this;

    public sealed override MKind Kind => MKind.Function;

    protected override MType PlainType => Signature;

    internal override MMarks? Marks => marks;

    internal override MValue Marked(MMarks? marks)
    {
        var other = (MFunction)MemberwiseClone();
        other.marks = marks;
        return other;
    }

    /// <summary>The error of a call with too few or too many arguments.</summary>
    internal MException WrongCount(MValue[] arguments) =>
        MException.Expression($"The function was given {arguments.Length} arguments and takes {(Signature.Required == Signature.Names.Count ? "" : Signature.Required + " to ")}{Signature.Names.Count}.",
            new MRecord(("Pattern", MNull.Value), ("Arguments", MList.Of(arguments))));

    /// <summary>A function a program gives to formulas.</summary>
    /// <param name="signature">Its parameters and result.</param>
    /// <param name="body">What it does; it is given a value for each parameter, null for those left out.</param>
    public static MFunction Of(MFunctionType signature, Func<MValue[], MValue> body)
    {
        ArgumentNullException.ThrowIfNull(signature);
        ArgumentNullException.ThrowIfNull(body);
        return new Given(signature, body);
    }

    sealed class Given(MFunctionType signature, Func<MValue[], MValue> body) : MFunction
    {
        readonly object identity = new();

        public override MFunctionType Signature => signature;

        internal override object Identity => identity;

        public override MValue Invoke(params MValue[] arguments) => body(Checked(arguments));
    }

    /// <summary>The arguments of a call as the function takes them: counted, their kinds checked, null for those left out.</summary>
    internal MValue[] Checked(MValue[] arguments)
    {
        var signature = Signature;
        var count = signature.Names.Count;
        if (arguments.Length > count || arguments.Length < signature.Required)
            throw WrongCount(arguments);
        for (var i = 0; i < arguments.Length; i++)
        {
            if (!signature.Types[i].Accepts(arguments[i]))
                throw MException.NotOfType(arguments[i], signature.Types[i]);
        }
        if (arguments.Length == count)
            return arguments;
        var all = new MValue[count];
        arguments.CopyTo(all, 0);
        Array.Fill(all, MNull.Value, arguments.Length, count - arguments.Length);
        return all;
    }
}
