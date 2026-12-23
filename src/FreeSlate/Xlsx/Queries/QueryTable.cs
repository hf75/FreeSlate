using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

/// <summary>How a refresh makes room where more rows come, and what becomes of cells where fewer do, as Excel's dialog of a query table asks.</summary>
public enum RefreshStyle
{
    /// <summary>Cells are put in for new rows, in the columns of the data, and taken out for rows that are gone.</summary>
    InsertCells,
    /// <summary>Empty cells below are used, and whole rows put in where they do not do; cells of rows that are gone are cleared.</summary>
    InsertRows,
    /// <summary>What lies below is written over; cells of rows that are gone are cleared.</summary>
    Overwrite,
}

/// <summary>
/// A place of a sheet that is filled from outside the workbook, by a query or another connection: a table, or a plain range as
/// Excel had before there were tables. Refreshing it fetches the rows anew and puts them where the old ones were, with room
/// made for new ones, formats, formulas and what else hangs on the cells kept.
/// </summary>
public sealed partial class QueryTable
{
    internal QueryTable(Workbook book, string part) => (Workbook, Part, Sheet) = (book, part, book.Sheets[0]);

    internal Workbook Workbook { get; }

    /// <summary>The part that describes it.</summary>
    internal string Part { get; }

    bool exists;

    /// <summary>The sheet it stands on.</summary>
    public Worksheet Sheet { get; private set; }

    /// <summary>The table that is filled; null for a plain range.</summary>
    public Table? Table { get; private set; }

    internal void Load(Worksheet sheet, Table? table) => (Sheet, Table, exists) = (sheet, table, true);

    internal void Gone() => exists = false;

    /// <summary>Whether the workbook has it still.</summary>
    public bool Exists
    {
        get
        {
            _ = Workbook.QueryTableParts.All;
            return exists;
        }
    }

    internal XElement Now => Exists ? Workbook.Parts.Read(Part).Root! : throw new InvalidOperationException("The workbook has the query table no more.");

    bool Flag(string attribute, bool missing) => (string?)Now.Attribute(attribute) switch { null => missing, "1" or "true" => true, _ => false };

    /// <summary>Changes what the part says.</summary>
    internal void Change(Action<XElement> change)
    {
        _ = Now;
        var document = new XDocument(Workbook.Parts.Read(Part));
        change(document.Root!);
        Workbook.Parts.Write(Part, document);
        Workbook.Revision++;
    }

    void SetFlag(string attribute, bool value, bool missing) => Change(root => root.SetAttributeValue(attribute, value == missing ? null : value ? "1" : "0"));

    /// <summary>Its name (ExternalData_1), which a hidden name of the sheet for its cells has too.</summary>
    public string Name
    {
        get => (string?)Now.Attribute("name") is { } name ? XString.Decode(name) : "";
        set => Rename(value);
    }

    /// <summary>
    /// The cells it fills: the headers and the rows of the last refresh. A table's columns of the user's own right of the last
    /// that is filled and its row of totals are not among them. Null for a range whose name is gone.
    /// </summary>
    public RangeRef? Range => Table is { } table ? QueryFields.Read(this).Filled(table)
        : Workbook.Names.FirstOrDefault(n => ReferenceEquals(n.Sheet, Sheet) && string.Equals(n.Name, Workbook.QueryTableParts.CellsName(Name), StringComparison.OrdinalIgnoreCase)) is { } cells
            && Places.Read(Workbook, cells.Text, Sheet) is { } place && ReferenceEquals(place.Sheet, Sheet) ? place.Range : null;

    /// <summary>Writes the cells it fills under its name on the sheet.</summary>
    internal void Cells(RangeRef range, bool hidden)
    {
        var name = Workbook.Names.Put(Workbook.QueryTableParts.CellsName(Name), Places.Of(Sheet, range), Sheet);
        name.Hidden = hidden;
    }

    /// <summary>The number of the connection it is filled through; -1 for none.</summary>
    internal int ConnectionId => int.TryParse((string?)Now.Attribute("connectionId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) ? id : -1;

    /// <summary>The connection it is filled through; null where the workbook has it no more.</summary>
    public WorkbookConnection? Connection
    {
        get => Workbook.Connections.Find(ConnectionId);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value.Workbook != Workbook || !value.Exists)
                throw new ArgumentException("The connection is not one of the workbook.", nameof(value));
            Change(root => root.SetAttributeValue("connectionId", value.Id));
        }
    }

    /// <summary>The query that fills it; null where another connection does.</summary>
    public Query? Query => Connection?.Query;

    /// <summary>Whether the names of the columns stand above the rows; for a table whether it shows its headers.</summary>
    public bool Headers
    {
        get => Table?.ShowHeaders ?? Flag("headers", true);
        set
        {
            // A plain range learns of it by the next refresh.
            if (Table is { } table)
                table.ShowHeaders = value;
            else
                SetFlag("headers", value, true);
        }
    }

    /// <summary>What the part says of the headers.</summary>
    internal bool HeadersSaid
    {
        get => Flag("headers", true);
        set => Change(root =>
        {
            root.SetAttributeValue("headers", value ? null : "0");
            root.Element(root.Name.Namespace + "queryTableRefresh")?.SetAttributeValue("headersInLastRefresh", value ? null : "0");
        });
    }

    /// <summary>Whether the headers are bold where cells do not keep their formats: the format of old for tables from outside has them so.</summary>
    internal bool BoldHeaders => Flag("applyFontFormats", true);

    /// <summary>Whether a column in front of the data numbers the rows, from 0; in a table its name is _RowNum.</summary>
    public bool RowNumbers
    {
        get => Flag("rowNumbers", false);
        set => SetFlag("rowNumbers", value, false);
    }

    /// <summary>Whether the formulas right beside a plain range go on beside new rows; those of a table's own columns do in any case.</summary>
    public bool FillFormulas
    {
        get => Flag("fillFormulas", false);
        set => SetFlag("fillFormulas", value, false);
    }

    /// <summary>Whether cells keep their formats, and new rows take those the rows have in common.</summary>
    public bool KeepFormats
    {
        get => Flag("preserveFormatting", true);
        set => SetFlag("preserveFormatting", value, true);
    }

    /// <summary>
    /// Whether columns are known again by their names in the source: they keep what hangs on them, and the user's own columns,
    /// the sort and the filters their places ("Preserve column sort/filter/layout").
    /// </summary>
    public bool KeepColumns
    {
        get => (string?)Now.Elements().FirstOrDefault(e => e.Name.LocalName == "queryTableRefresh")?.Attribute("preserveSortFilterLayout") is not ("0" or "false") && (Table != null || Now.HasElements);
        set => Change(root =>
        {
            var refresh = root.Element(root.Name.Namespace + "queryTableRefresh");
            if (refresh == null)
                root.AddFirst(refresh = new XElement(root.Name.Namespace + "queryTableRefresh"));
            refresh.SetAttributeValue("preserveSortFilterLayout", value ? null : "0");
        });
    }

    /// <summary>Whether the columns of the sheet are made as wide as what they hold.</summary>
    public bool FitColumns
    {
        get => Flag("adjustColumnWidth", true);
        set => SetFlag("adjustColumnWidth", value, true);
    }

    /// <summary>Whether the file keeps the rows; one without them is filled as it is opened.</summary>
    public bool SaveData
    {
        get => !Flag("removeDataOnSave", false);
        set => SetFlag("removeDataOnSave", !value, false);
    }

    /// <summary>Whether it is refreshed as the workbook is opened.</summary>
    public bool RefreshOnOpen
    {
        get => Flag("refreshOnLoad", false);
        set
        {
            SetFlag("refreshOnLoad", value, false);
            if (Connection is { } connection)
                connection.RefreshOnOpen = value;
        }
    }

    /// <summary>Whether the user can go on working while it is refreshed.</summary>
    public bool InBackground
    {
        get => Flag("backgroundRefresh", true);
        set => SetFlag("backgroundRefresh", value, true);
    }

    /// <summary>Whether it can be refreshed at all.</summary>
    public bool RefreshAllowed
    {
        get => !Flag("disableRefresh", false);
        set => SetFlag("disableRefresh", !value, false);
    }

    /// <summary>How room is made where the number of rows changes.</summary>
    public RefreshStyle Style
    {
        get => (string?)Now.Attribute("growShrinkType") switch { "insertClear" => RefreshStyle.InsertRows, "overwriteClear" => RefreshStyle.Overwrite, _ => RefreshStyle.InsertCells };
        set => Change(root => root.SetAttributeValue("growShrinkType", value switch { RefreshStyle.InsertRows => "insertClear", RefreshStyle.Overwrite => "overwriteClear", _ => null }));
    }

    /// <summary>The values the connection's command asks for each time.</summary>
    public IReadOnlyList<ConnectionParameter> Parameters => Connection?.Parameters ?? [];

    /// <summary>
    /// Cuts the cells off from their source, as Excel's "Unlink": they keep what they hold, a table is an ordinary one from now
    /// on. The connection stays in the workbook.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void Delete()
    {
        _ = Now;
        if (Refusals.Protection(Sheet) != null)
            throw new InvalidOperationException(Refusals.Protected);
        Workbook.AllOrNothing(() =>
        {
            var (connection, cells) = (Connection, Workbook.QueryTableParts.CellsName(Name));
            Workbook.QueryTableParts.Remove(this);
            Workbook.Names.Remove(cells, Sheet);
            if (Table is { } table)
                QueryFields.Unlink(table);
            if (connection != null)
                QueryTables.Left(connection);
            Workbook.Edited();
        });
    }

    public override string ToString() => exists ? $"{Sheet.Name}!{Range}" : "";
}
