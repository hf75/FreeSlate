using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate.Xlsx.Pivot;

// Records that come from outside the workbook, through a connection.
public sealed partial class PivotCache
{
    const string DefinitionType = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";

    /// <summary>The number of the connection the cache takes its records from, -1 where it takes them from elsewhere.</summary>
    internal int ConnectionId => Root.Element(Main + "cacheSource") is { } source && (string?)source.Attribute("type") == "external" &&
        int.TryParse((string?)source.Attribute("connectionId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) ? id : -1;

    /// <summary>The connection the cache takes its records from; null where it takes them from the workbook.</summary>
    public WorkbookConnection? Connection => Workbook.Connections.Find(ConnectionId);

    /// <summary>Makes a cache of what a connection gave.</summary>
    internal static PivotCache Of(WorkbookConnection connection, SourceCells source)
    {
        var book = connection.Workbook;
        var main = XNamespace.Get("http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        var root = new XElement(main + "pivotCacheDefinition", new XAttribute(XNamespace.Xmlns + "r", RelationshipsNamespace), new XAttribute(XName.Get("id", RelationshipsNamespace), "rId1"),
            new XAttribute("refreshedDate", "0"), new XAttribute("createdVersion", "8"), new XAttribute("refreshedVersion", "8"), new XAttribute("minRefreshableVersion", "3"), new XAttribute("recordCount", "0"),
            new XElement(main + "cacheSource", new XAttribute("type", "external"), new XAttribute("connectionId", connection.Id)), new XElement(main + "cacheFields", new XAttribute("count", "0")));
        var part = SheetParts.Free(book.Package, "/xl/pivotCache/pivotCacheDefinition", ".xml");
        book.AddPivotCacheEntry(SheetParts.Add(book.Package, book.PartName, part, PackageParts.Bytes(new XDocument(root)), book.PivotRelationship("pivotCacheDefinition"), DefinitionType));
        var cache = book.CacheOf(part);
        cache.Renew(Outside(source));
        return cache;
    }

    /// <summary>Takes the records a connection gave in place of the old ones, and lays out every pivot table that summarizes them.</summary>
    internal void Refill(SourceCells source) => Refresh(null, source: () => Outside(source));

    /// <summary>Asks the connection the cache takes its records from.</summary>
    void RefreshOutside()
    {
        var connection = Connection ?? throw new InvalidOperationException(PivotSource.Outside);
        if (connection.Refresh().FirstOrDefault(r => r.Records == this) is { Error: { } error })
            throw new InvalidOperationException(error);
    }

    /// <summary>
    /// The rows of a source as records: moments are dates, also times alone, which count from the 30th of December 1899
    /// (measured: 01:02:03 is 1899-12-30T01:02:03); no field has a number format of its own.
    /// </summary>
    static PivotSource Outside(SourceCells source)
    {
        var (columns, rows) = (source.Columns, source.Rows);
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var (names, values) = (new string[columns.Count], new PivotValue[columns.Count][]);
        for (var c = 0; c < names.Length; c++)
        {
            taken.Add(names[c] = PivotSource.Unique(columns[c].Name.Length > 0 ? columns[c].Name : "Column" + (c + 1).ToString(CultureInfo.InvariantCulture), taken));
            var dated = columns[c].Type is SourceType.Date or SourceType.DateTime or SourceType.DateTimeZone or SourceType.Time;
            values[c] = new PivotValue[rows.Count];
            for (var r = 0; r < rows.Count; r++)
                values[c][r] = dated && rows[r][c].IsNumber ? PivotValue.FromDate(rows[r][c].Number) : PivotValue.FromCell(rows[r][c]);
        }
        return new PivotSource { Names = names, Values = values, Formats = new int[names.Length], Count = rows.Count };
    }
}
