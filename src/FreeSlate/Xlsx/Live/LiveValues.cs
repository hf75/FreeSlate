using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx;

/// <summary>
/// The values formulas get from other programs while these run: by the function RTD, and by DDE links (=Prices|Bank!Euro). The
/// engine starts no program and asks none itself. <see cref="Source"/> says what there is when a formula asks first, and
/// <see cref="Set(LiveTopic, CellValue)"/> tells of every new value; the next <see cref="Workbook.Recalculate"/> calculates the
/// formulas that show it. Without a source formulas keep the values the file gives them.
/// </summary>
/// <remarks>
/// What a file's formulas ask for was written by whoever made the file, and a DDE link may name any program at all with any
/// command (cmd|'/c …'!A1): a source answers for the programs it knows, by their names, and starts nothing a file names.
/// </remarks>
public sealed class LiveValues
{
    readonly Workbook book;
    readonly Dictionary<(LiveKind Kind, string Program, string About, string Names), LiveTopic> topics = [];
    Func<LiveTopic, CellValue?>? source;

    internal LiveValues(Workbook book) => this.book = book;

    /// <summary>
    /// Says what value there is for a topic when a formula asks for it the first time; null where there is none yet, or where the source
    /// does not know the program: RTD is #N/A then, a DDE link shows what the file keeps of it, else #BLOCKED!, as in an Excel that may
    /// not start the program. It is asked while the workbook calculates: it should answer at once and tell of the value later.
    /// </summary>
    public Func<LiveTopic, CellValue?>? Source
    {
        get => source;
        set
        {
            source = value;
            // Those asked for of the source before are nobody's any more.
            foreach (var topic in topics.Values)
                topic.Shown.Left = null;
            topics.Clear();
            book.Edited();
        }
    }

    /// <summary>Told of a topic no formula asks for any more, after the calculation that showed it: what sends its values can stop.</summary>
    public Action<LiveTopic>? Unused { get; set; }

    /// <summary>The topics formulas ask for, as far as they were calculated since there is a source.</summary>
    public IReadOnlyList<LiveTopic> Topics => [.. topics.Values];

    /// <summary>
    /// Gives a topic a new value. The formulas that show it wait for the next calculation, as they do for a cell that changed
    /// (<see cref="Workbook.NeedsCalculation"/>).
    /// </summary>
    public void Set(LiveTopic topic, CellValue value)
    {
        ArgumentNullException.ThrowIfNull(topic);
        Set(topic, Value.From(value));
    }

    /// <summary>Gives a topic several values in rows and columns, as a DDE link to a range has them (=Prices|Bank!'R1C1:R3C2').</summary>
    public void Set(LiveTopic topic, CellValue[,] values)
    {
        ArgumentNullException.ThrowIfNull(topic);
        Set(topic, new FunctionResult(values).ToValue(book));
    }

    void Set(LiveTopic topic, Value value)
    {
        if (topic.Shown.Value is var had && !had.IsArray && !value.IsArray && had.ToCell().Equals(value.ToCell()))
            return;
        topic.Shown.Value = value;
        // One nobody asks for any more is known to its holder alone.
        if (topics.TryGetValue(Key(topic.Kind, topic.Program, topic.About, topic.Names), out var known) && known == topic)
        {
            book.Calculator.Outside.Renewed(topic.Shown);
            if (topic.Kind == LiveKind.Dde)
                book.Links.Keep(topic.Program, topic.About, topic.Names[0], value);
        }
    }

    /// <summary>Asks the source anew for all that formulas want by one of the ways, or of one program about one subject (<see cref="Workbook.UpdateLink"/>).</summary>
    internal void AskAgain(LiveKind kind, string? program = null, string? about = null)
    {
        foreach (var topic in topics.Values.Where(t => t.Kind == kind && (program == null || string.Equals(t.Program, program, StringComparison.OrdinalIgnoreCase) && string.Equals(t.About, about, StringComparison.OrdinalIgnoreCase))).ToList())
        {
            if (source?.Invoke(topic) is { } value)
                Set(topic, value);
        }
    }

    /// <summary>What a program and a computer are called does not depend on capitals, what is asked of them may.</summary>
    static (LiveKind, string, string, string) Key(LiveKind kind, string program, string about, IReadOnlyList<string> names) =>
        (kind, program.ToUpperInvariant(), about.ToUpperInvariant(), string.Join('\0', kind == LiveKind.Dde ? names.Select(n => n.ToUpperInvariant()) : names));

    /// <summary>The value a formula asks for; the topic is made where it is new. Null without a source, unless the formula has no value to keep: then what stands for none.</summary>
    internal Value? Read(Evaluator evaluator, LiveKind kind, string program, string about, string[] names, Value? kept)
    {
        var key = Key(kind, program, about, names);
        if (!topics.TryGetValue(key, out var topic))
        {
            if (source == null && kept == null && !book.Calculator.Outside.Alone(evaluator))
            {
                book.Calculator.Outside.Read(evaluator, book.Calculator.Outside.Kept);
                return null;
            }
            topic = new LiveTopic(kind, program, about, names, kept ?? (kind == LiveKind.Dde ? Value.Of(Rich.RichMaker.NoProgram) : Value.Fail(CellError.NotAvailable)));
            try
            {
                if (source?.Invoke(topic) is { } value)
                {
                    topic.Shown.Value = Value.From(value);
                    if (kind == LiveKind.Dde)
                        book.Links.Keep(program, about, names[0], topic.Shown.Value);
                }
            }
            catch (Exception)
            {
                // What goes wrong in the program is no end of the calculation: there is no value then.
            }
            topics[key] = topic;
            topic.Shown.Left = () =>
            {
                topics.Remove(key);
                if (source != null)
                    Unused?.Invoke(topic);
            };
        }
        return book.Calculator.Outside.Read(evaluator, topic.Shown);
    }

    /// <summary>The topics RTD asks for, with the cells that do: what a file keeps of them (volatileDependencies).</summary>
    internal IEnumerable<LiveTopic> RealTime => topics.Values.Where(t => t.Kind == LiveKind.RealTime && t.Shown.Readers.Count > 0);
}
