using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Mashup;

/// <summary>
/// Evaluates formulas in Power Query's language (M). Give it a text and it gives the value; what lies in the value
/// (rows of a table, fields of a record) is worked out when somebody reads it, so errors come up there too.
/// </summary>
/// <remarks>
/// One engine serves one run: it is made for a host and can be cancelled, and what was worked out stays: the queries of a
/// section (<see cref="Load"/>) are each evaluated once, however many use them. It is not for several threads at once.
/// </remarks>
public sealed class MashupEngine
{
    readonly Dictionary<string, MValue> known = new(StringComparer.Ordinal);
    Sections? sections;
    MRecord? shared;

    /// <param name="host">What the formulas are given from outside; null for nothing. The thread waits for an answer that takes its time (<see cref="RunAsync"/> does without).</param>
    /// <param name="cancellation">Ends the run: whatever is being worked out throws <see cref="OperationCanceledException"/>.</param>
    public MashupEngine(IMashupHost? host = null, CancellationToken cancellation = default) : this(host, new MashupAnswers.Evaluation(new MashupAnswers(waits: true)), cancellation)
    {
    }

    internal MashupEngine(IMashupHost? host, MashupAnswers.Evaluation answers, CancellationToken cancellation) => (Host, Answers, Cancellation) = (host ?? new Nobody(), answers, cancellation);

    sealed class Nobody : IMashupHost;

    /// <summary>
    /// Works something out without ever waiting in a thread for what the host answers, as a program with a window or one in a
    /// browser needs it. Where an answer takes its time, the work is given up at that place, the answer is awaited, and the work is
    /// done again from its beginning with a new engine and the answer at hand, until none is missing. What was asked for
    /// once is not asked for again, and the clock and numbers by chance say the same each time.
    /// </summary>
    /// <param name="host">What the formulas are given from outside; null for nothing.</param>
    /// <param name="work">
    /// The work: it evaluates formulas with the engine it is given and reads all it wants of their values, whose rows and fields
    /// are worked out only then: <c>engine =&gt; ((MTable)engine.Evaluate(text)).Rows.ToList()</c>. It should change nothing elsewhere.
    /// </param>
    /// <param name="cancellation">Ends the run.</param>
    /// <exception cref="MException">What was worked out has an error in place of a value.</exception>
    /// <exception cref="OperationCanceledException">The run was cancelled.</exception>
    public static Task<T> RunAsync<T>(IMashupHost? host, Func<MashupEngine, T> work, CancellationToken cancellation = default)
    {
        ArgumentNullException.ThrowIfNull(work);
        return new MashupAnswers(waits: false).Run(host, work, cancellation);
    }

    /// <summary>What the formulas are given from outside.</summary>
    public IMashupHost Host { get; }

    /// <summary>Whether the run is to end. Functions that go on without calling others look at it now and then.</summary>
    public CancellationToken Cancellation { get; }

    /// <summary>The functions whose trees are being made (<c>ItemExpression.From</c>).</summary>
    internal HashSet<Code> Described { get; } = [];

    DateTimeOffset? now;

    /// <summary>The moment the run looked at the clock first; it stays the same for all who ask (<c>DateTime.FixedLocalNow</c>).</summary>
    internal DateTimeOffset Now => now ??= Clock;

    /// <summary>The moment it is.</summary>
    internal DateTimeOffset Clock => Answers.Noted(() => Host.Now);

    string? activity;

    /// <summary>What names this run apart from others (<c>Diagnostics.ActivityId</c>).</summary>
    internal string Activity => activity ??= Answers.Noted(Guid.NewGuid).ToString();

    /// <summary>What the host answered in this run.</summary>
    internal MashupAnswers.Evaluation Answers { get; }

    MCulture? culture;

    /// <summary>How numbers and dates are written where a formula names no region.</summary>
    internal MCulture Culture => culture ??= MCulture.Find(Host.Region) ?? MCulture.Invariant;

    /// <summary>All names of the library with their values (<c>#shared</c>), and those of the queries that were loaded.</summary>
    public MRecord Shared => shared ??= sections == null ? Library.Record(this) : Library.Record(this).With(sections.SharedRecord);

    /// <summary>
    /// Makes the queries of a section known. Formulas use them by their names, or by that of the section too
    /// (Section1!Orders); each is worked out when somebody asks for it first. A name in a query that means nothing is an
    /// error for those who ask for its value and for nobody else.
    /// </summary>
    /// <exception cref="InvalidOperationException">A section of the name is loaded already.</exception>
    public void Load(MashupSection section)
    {
        ArgumentNullException.ThrowIfNull(section);
        (sections ??= new Sections(this)).Load(section);
        shared = null;
    }

    /// <summary>The value of a query of the sections that were loaded.</summary>
    /// <param name="name">Its name as it is meant: "Changed Orders".</param>
    /// <exception cref="MException">The query has an error in place of a value.</exception>
    /// <exception cref="InvalidOperationException">There is no query of the name.</exception>
    public MValue ValueOf(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        var query = sections?.Find(name) ?? throw new InvalidOperationException($"There is no query \"{name}\".");
        return query.Value;
    }

    /// <summary>The value of an expression; its names mean what the library has.</summary>
    /// <param name="formula">The text: "List.Sum({1, 2})", "let a = 1 in a + 1".</param>
    /// <exception cref="MashupSyntaxException">The text is no expression, or names mean nothing.</exception>
    /// <exception cref="MException">The expression has an error in place of a value.</exception>
    public MValue Evaluate(string formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        return Run(MashupParser.ReadExpression(formula), formula, (name, _) => Named(name), Member, false);
    }

    /// <summary>The value of an expression whose names mean the fields of a record, and nothing else but these; it knows no sections either.</summary>
    /// <param name="formula">The text.</param>
    /// <param name="names">What its names mean.</param>
    public MValue Evaluate(string formula, MRecord names)
    {
        ArgumentNullException.ThrowIfNull(formula);
        ArgumentNullException.ThrowIfNull(names);
        // #shared means these names too, not those of the library (measured: Expression.Evaluate("#shared") is an empty record).
        return Run(MashupParser.ReadExpression(formula), formula, (name, _) => name switch
        {
            "#shared" => names,
            "#sections" => MRecord.Empty,
            _ => names.Names.IndexOf(name) is var i && i >= 0 ? names[i] : Intrinsic(name),
        }, (_, _) => null, false);
    }

    /// <summary>The value of a member of a section.</summary>
    internal MValue EvaluateMember(MashupExpression expression, string text, Func<string, bool, MReference?> names) => Run(expression, text, names, Member, true);

    MReference? Member(string section, string name) => sections?.Find(section, name);

    MValue Run(MashupExpression expression, string text, Func<string, bool, MReference?> names, Func<string, string, MReference?> members, bool isMember)
    {
        var code = new Compiler(this, text, names, members, isMember).Compile(expression);
        try
        {
            return DeepStack.IsLow ? DeepStack.Go(() => code.Evaluate(null), MException.TooDeep) : code.Evaluate(null);
        }
        catch (OutOfMemoryException)
        {
            // A text or a list got too long: a few letters do that ("a" doubled forty times).
            throw MException.NoMemory();
        }
    }

    /// <summary>What a name means that no formula defines: a query, or a member of the library; null for none.</summary>
    internal MReference? Named(string name)
    {
        if (sections?.Find(name) is { } query)
            return query;
        if (known.TryGetValue(name, out var value))
            return value;
        return Intrinsic(name) ?? (Library.Find(this, name) is { } found ? known[name] = found : null);
    }

    /// <summary>What the names mean that formulas write with a number sign: they are there whatever other names are.</summary>
    MReference? Intrinsic(string name) => name switch
    {
        "#shared" => MDelayed.Of(() => Shared),
        "#sections" => sections == null ? MRecord.Empty : MDelayed.Of(() => sections.Record),
        _ when name.StartsWith('#') => known.TryGetValue(name, out var value) ? value : Library.Find(this, name) is { } found ? known[name] = found : null,
        _ => null,
    };
}
