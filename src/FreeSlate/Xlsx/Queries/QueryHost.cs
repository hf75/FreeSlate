using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// What the queries of a workbook are given from outside when the engine evaluates them: the region the workbook's queries
/// were written for, its clock, the time zone of the machine. Files, pages and databases they ask for are refused; a
/// program that has them derives from this class, says again that its class is an <see cref="IMashupHost"/>, gives what it
/// wants to give, and puts it into <see cref="WorkbookQueries.Host"/>.
/// </summary>
public class QueryHost(Workbook workbook) : IMashupHost
{
    /// <summary>The workbook the queries belong to.</summary>
    public Workbook Workbook { get; } = workbook ?? throw new ArgumentNullException(nameof(workbook));

    /// <summary>The region the workbook's queries say, as Excel's options of queries have it; the workbook's own where they say none.</summary>
    public virtual string Region => Workbook.Queries.Region;

    /// <summary>The moment the workbook's clock shows.</summary>
    public virtual DateTimeOffset Now
    {
        get
        {
            var now = Workbook.Clock?.Invoke() ?? DateTime.Now;
            return now.Kind == DateTimeKind.Utc ? TimeZoneInfo.ConvertTime(new DateTimeOffset(now), TimeZone) : new DateTimeOffset(DateTime.SpecifyKind(now, DateTimeKind.Unspecified), TimeZone.GetUtcOffset(now));
        }
    }

    /// <summary>The time zone of what formulas call local; the system's.</summary>
    public virtual TimeZoneInfo TimeZone => TimeZoneInfo.Local;
}
