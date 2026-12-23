namespace FreeSlate.Xlsx.Model;

/// <summary>How far a run of a query or formula may go, and what it is told from outside.</summary>
public sealed class DaxOptions
{
    /// <summary>What a run without options has.</summary>
    internal static readonly DaxOptions Default = new();

    /// <summary>Ends the run early.</summary>
    public CancellationToken Cancellation { get; init; }

    /// <summary>The most rows a table may have that a formula makes; beyond them the run ends with <see cref="DaxError.Limit"/>.</summary>
    public int MostRows { get; init; } = 20_000_000;

    /// <summary>Where random numbers start: with the same seed RAND and SAMPLE give the same; null for others each time.</summary>
    public int? Seed { get; init; }

    /// <summary>What NOW and TODAY give; null for the time of the run.</summary>
    public DateTime? Now { get; init; }

    /// <summary>The values of the parameters a query names with an @.</summary>
    public IReadOnlyDictionary<string, ModelValue>? Parameters { get; init; }

    /// <summary>Who asks: what USERNAME gives.</summary>
    public string? UserName { get; init; }

    /// <summary>The user as USERPRINCIPALNAME gives it, an address; null for the same as <see cref="UserName"/>.</summary>
    public string? UserPrincipalName { get; init; }

    /// <summary>What CUSTOMDATA gives.</summary>
    public string? CustomData { get; init; }

    /// <summary>Calculates every row and cell by itself: checks hold what is calculated for many at once against it.</summary>
    internal bool OneByOne { get; init; }

    /// <summary>
    /// How many cells of a grouping are calculated at once: where there would be more they come in parts, and only those for which a row behind the
    /// formulas is left to see (<see cref="Dax.Origins"/>).
    /// </summary>
    internal int MostCells { get; init; } = 1 << 20;
}
