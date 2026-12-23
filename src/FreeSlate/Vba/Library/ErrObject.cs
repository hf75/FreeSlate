namespace FreeSlate.Vba.Library;

/// <summary>Err: the error that happened last, and the way to raise one.</summary>
sealed class ErrObject(VbaMachine machine) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<ErrObject>("ErrObject", t =>
    {
        t.Property("Number As Long", o => o.Number, (o, value) => o.Number = value, "The error's number, 0 for none.");
        t.Property("Description As String", o => o.Description, (o, value) => o.Description = value, "What the error is, in words.");
        t.Property("Source As String", o => o.Source, (o, value) => o.Source = value, "Where the error comes from: the project's name, or what an object said.");
        t.Property("HelpFile As String", o => o.HelpFile, (o, value) => o.HelpFile = value, "The file with help for the error.");
        t.Property("HelpContext As Long", o => o.HelpContext, (o, value) => o.HelpContext = value, "The number of the help's topic.");
        t.Get("LastDllError As Long", o => o.LastDllError, "The number of the error a declared procedure left.");
        t.Method("Clear", o => o.Clear(), "Forgets the error.");
        t.Method("Raise(Number As Long, [Source], [Description], [HelpFile], [HelpContext])", (o, a) => throw o.Raised(a), "Raises an error.");
        t.Default("Number");
        t.Extensible();
        // "New ErrObject" compiles; Windows knows no such class when it runs.
        t.Create(_ => throw new VbaException(unchecked((int)0x80040154), "Class not registered"));
    });

    public override VbaType Type => Described;

    public int Number { get; private set; }
    public string Description { get; private set; } = "";
    public string Source { get; private set; } = "";
    public string HelpFile { get; private set; } = "";
    public int HelpContext { get; private set; }

    /// <summary>What a declared procedure left: the host tells it, see <see cref="IVbaHost.CallDeclared"/>.</summary>
    public int LastDllError { get; set; }

    /// <summary>The number of the line the error was in (Erl).</summary>
    public int Line { get; set; }

    public void Clear() => (Number, Description, Source, HelpFile, HelpContext) = (0, "", "", "", 0);

    /// <summary>An error happened.</summary>
    /// <param name="error">The error.</param>
    /// <param name="project">The name of the project that runs, which is the source where the error names none.</param>
    public void Take(VbaException error, string project) =>
        (Number, Description, Source, HelpFile, HelpContext) = (error.Number, error.Message, error.ErrorSource ?? project, error.HelpFile.Length > 0 ? error.HelpFile : VbaErrors.HelpFile,
            error.HelpContext != 0 || error.HelpFile.Length > 0 ? error.HelpContext : VbaErrors.Topic(error.Number, error.Message != VbaErrors.Undefined));

    /// <summary>Err.Raise: what is left out is what Err still says, or what the number means.</summary>
    VbaException Raised(in VbaArguments a)
    {
        var number = VbaErrors.Seen((int)a[0].bits);
        if (number is 0 or > 65535)
            throw VbaErrors.Invalid();
        var region = machine.Region;
        return new VbaException(number, a.Has(2) ? region.ToText(a[2]) : Description.Length > 0 ? Description : null, a.Has(1) ? region.ToText(a[1]) : Source.Length > 0 ? Source : null, a.Has(3) ? region.ToText(a[3]) : HelpFile,
            a.Has(4) ? region.ToLong(a[4]) : HelpContext);
    }
}
