using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What a refresh did with one place that is filled from outside the workbook.</summary>
public sealed class RefreshResult
{
    internal RefreshResult(WorkbookConnection? connection) => Connection = connection;

    /// <summary>The connection that was asked; null for the records of pivot tables over data of the workbook itself.</summary>
    public WorkbookConnection? Connection { get; }

    /// <summary>The table or range that was filled; null where the rows went into pivot tables or nowhere.</summary>
    public QueryTable? Table { get; internal init; }

    /// <summary>The records of pivot tables that were fetched; null where a sheet was filled.</summary>
    public PivotCache? Records { get; internal init; }

    /// <summary>The table of the data model that was filled; null for all other places.</summary>
    public Model.ModelTable? ModelTable { get; internal init; }

    /// <summary>The XML map whose document was fetched; null for all other places.</summary>
    public XmlMap? XmlMap { get; internal init; }

    /// <summary>How many rows the source gave.</summary>
    public int Rows { get; internal init; }

    /// <summary>In how many rows the source gave an error in place of a value: those cells are empty.</summary>
    public int Errors { get; internal init; }

    /// <summary>Whether rows are missing because the sheet ends before them.</summary>
    public bool Cut { get; internal init; }

    /// <summary>Why the refresh failed, which leaves the cells as they were; null where it did not.</summary>
    public string? Error { get; internal init; }

    /// <summary>When the source had answered, in the time of the world (UTC).</summary>
    public DateTime Time { get; internal init; }

    public override string ToString() => $"{(Table != null ? Table.ToString() : ModelTable?.Name ?? XmlMap?.Name ?? Connection?.Known ?? Records?.SourceName)}: {Error ?? $"{Rows} rows"}";
}

/// <summary>What a refresh does beside fetching.</summary>
public sealed class RefreshOptions
{
    /// <summary>
    /// The name of a step of <see cref="Workbook.History"/> that holds what the refresh changes. It begins once the sources
    /// have answered, so that what a user does while they are asked is no part of it. Null where the program begins its steps
    /// itself.
    /// </summary>
    public string? Step { get; init; }

    /// <summary>
    /// Which connections a refresh of the workbook asks: null for those of Excel's "Refresh All"
    /// (<see cref="WorkbookConnection.RefreshWithAll"/>). A program that has opened a workbook refreshes so what is to be
    /// refreshed then (<see cref="WorkbookConnection.RefreshOnOpen"/>).
    /// </summary>
    public Func<WorkbookConnection, bool>? Which { get; init; }

    /// <summary>Is told of each connection right before it is asked.</summary>
    public IProgress<WorkbookConnection>? Progress { get; init; }
}
