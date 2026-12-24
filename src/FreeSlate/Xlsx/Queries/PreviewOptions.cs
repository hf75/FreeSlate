using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What a preview of a query is to show.</summary>
public sealed record PreviewOptions
{
    readonly int rows = 1000, frequent = 100;

    /// <summary>How many rows are fetched and shown, 1,000 where nobody says otherwise, as in Excel's query editor.</summary>
    public int Rows
    {
        get => rows;
        init
        {
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            rows = value;
        }
    }

    /// <summary>What the columns are measured by (<see cref="PreviewColumn.Profile"/>).</summary>
    public PreviewProfile Profile { get; init; } = PreviewProfile.Rows;

    /// <summary>How many of the most frequent values a profile names.</summary>
    public int FrequentValues
    {
        get => frequent;
        init
        {
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            frequent = value;
        }
    }

    /// <summary>
    /// What sources answered to other previews, so that a look at the next step does not ask them again; null to ask anew. As
    /// long as a program hands on the same ones, the previews show the state of the first, as those of the editor do until
    /// "Refresh Preview".
    /// </summary>
    public PreviewAnswers? Answers { get; init; }
}

/// <summary>Which rows the profile of a column looks at.</summary>
public enum PreviewProfile
{
    /// <summary>The rows the preview shows.</summary>
    Rows,
    /// <summary>All rows there are, which takes as long as loading the query.</summary>
    AllRows,
    /// <summary>None: there are no profiles.</summary>
    None,
}

/// <summary>What sources answered to previews of a workbook's queries (<see cref="PreviewOptions.Answers"/>). It is kept as long as the program keeps this object.</summary>
public sealed class PreviewAnswers
{
    readonly MashupAnswers waiting = new(waits: true), coming = new(waits: false);

    /// <summary>Those for a thread that waits, or those for one that does not.</summary>
    internal MashupAnswers Of(bool waits) => waits ? waiting : coming;
}
