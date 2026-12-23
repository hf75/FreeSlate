using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// What the parts of a workbook refer to: its formulas' sheets, names and links, read from the binary workbook or
/// gathered for the one that is written.
/// </summary>
sealed class ExchangeContext
{
    /// <summary>What could not be carried over.</summary>
    public required Diagnostics Diagnostics { get; init; }

    // When a workbook is written.

    /// <summary>The tables formulas name by number.</summary>
    public FormulaTables? Tables { get; init; }

    /// <summary>What turns formulas into tokens.</summary>
    public TokenWriter? Tokens { get; init; }

    /// <summary>What its colors look like.</summary>
    public Styles.Stylesheet? Styles { get; init; }

    // When a workbook is read.

    /// <summary>What the numbers in tokens stand for.</summary>
    public Book? Book { get; init; }

    /// <summary>The first cell of the areas the rules that follow are for: their relative references count from it.</summary>
    public CellRef Origin;

    /// <summary>The last row of the table that is written, where its totals stand.</summary>
    public int Last;

    /// <summary>The cells of the rules that follow, which markup names behind them (xm:sqref).</summary>
    public string? Areas;

    /// <summary>The names of the colors that follow in the records of a bar.</summary>
    public Queue<string>? Colors;

    /// <summary>Whether the rule that is read stands for itself; else it adds to one of an older kind.</summary>
    public bool Own;

    /// <summary>The rules whose bars stand without the value: what adds to such a rule says so as well.</summary>
    public readonly HashSet<string> Bare = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The names of the pivot cache that is written or read.</summary>
    public PivotNames? Fields;

    /// <summary>Whether the workbook counts its days from 1904.</summary>
    public bool Date1904;

    /// <summary>The number of the sheet that is written, as the workbook has it.</summary>
    public int SheetId;

    /// <summary>Whether the sheet that is written is a dialog.</summary>
    public bool Dialog;

    /// <summary>The part, as notes name it.</summary>
    public string Part = "";

    /// <summary>Turns a formula into tokens, which <see cref="Tokens"/> holds then; one that cannot be read is written as #REF!, as the engine cannot say more of it.</summary>
    public bool Encode(string formula, TokenPlace place, int row, int column)
    {
        if (FormulaParser.TryParse(formula, row, column) is { } parsed && Tokens!.Write(parsed, row, column, place))
            return true;
        Diagnostics.Note(Part, "a formula is written as #REF!: " + formula + (Tokens!.Problem is { } why ? " (" + why + ")" : ""));
        Tokens.Write(new ErrorNode(CellError.Reference, "#REF!"), row, column, place);
        return false;
    }

    /// <summary>Writes a formula with the lengths of its two parts; none as two zeros.</summary>
    public void Put(RecordWriter records, string? formula, TokenPlace place, int row, int column)
    {
        if (string.IsNullOrEmpty(formula))
        {
            records.I32(0).I32(0);
            return;
        }
        Encode(formula, place, row, column);
        Put(records);
    }

    /// <summary>Writes the formula that was turned into tokens last.</summary>
    public void Put(RecordWriter records) =>
        records.I32(Tokens!.Tokens.Length).Bytes(Tokens.Tokens).I32(Tokens.Extra.Length).Bytes(Tokens.Extra);

    /// <summary>The text of a formula from its tokens.</summary>
    public string Read(ReadOnlySpan<byte> tokens, ReadOnlySpan<byte> extra, TokenPlace place, int row, int column)
    {
        try
        {
            return FormulaReader.Read(tokens, extra, Book!, row, column, place switch
            {
                TokenPlace.Cell or TokenPlace.Array => FormulaPlace.Cell,
                TokenPlace.Name => FormulaPlace.Name,
                _ => FormulaPlace.Shared,
            });
        }
        catch (InvalidDataException e)
        {
            Diagnostics.Note(Part, e.Message);
            return "#REF!";
        }
    }
}
