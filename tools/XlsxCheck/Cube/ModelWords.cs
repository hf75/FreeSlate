using System.Globalization;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using XlsxCheck.Excel;
using XlsxCheck.Make;
using XlsxCheck.Model;

namespace XlsxCheck.Cube;

/// <summary>
/// The words of the scripts about the data model (40-model): <c>to-model Sales</c> a table of the workbook, <c>to-model Data!$A$1:$C$5</c> a range,
/// <c>out-of-model Sales</c>, <c>refresh-model [Sales]</c>, <c>relate Sales[Key] Products[Key] [inactive]</c>, <c>unrelate …</c>,
/// <c>relation-active … 0</c>, <c>measure Sales Total "SUM(Sales[Amount])"</c>, <c>measure-formula Total …</c>, <c>measure-name Total All</c>,
/// <c>measure-delete Total</c>; behind <c>given</c> also <c>column Sales Twice "[Qty]*2"</c>, <c>hierarchy Sales Path Color Product</c>,
/// <c>look Sales[Qty] format="#,0" hidden=1 sort=Key</c>, <c>dates Days[Day]</c>; <c>totals Sales</c> a table's row of totals, <c>no-headers Sales</c>, <c>empty A1:B2</c>. The facts of a workbook with a model tell the model, its connections, and what the workbook says of it.
/// </summary>
public sealed class ModelWords : MakeWords
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    // ---------------------------------------------------------------- the engine

    static ModelTable Table(Workbook book, string name) => book.Model[name] ?? throw new ArgumentException("no table " + name);

    static Table SheetTable(Workbook book, string name) => book.Tables[name] ?? throw new ArgumentException("no table " + name);

    static ModelColumn Column(Workbook book, string name)
    {
        var bracket = name.IndexOf('[', StringComparison.Ordinal);
        return Table(book, name[..bracket])[name[(bracket + 1)..^1]] ?? throw new ArgumentException("no column " + name);
    }

    static ModelMeasure Measure(Workbook book, string name) => book.Model.Measure(name) ?? throw new ArgumentException("no measure " + name);

    static ModelRelationship Relationship(Workbook book, MakeLine line) =>
        book.Model.Relationships.FirstOrDefault(r => r.From == Column(book, line[0]) && r.To == Column(book, line[1])) ?? throw new ArgumentException("no relationship");

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "to-model":
                if (line[0].LastIndexOf('!') is > 0 and var mark)
                    book.Model.AddTable(book.Sheet(line[0][..mark].Trim('\''))!, line[0][(mark + 1)..].Replace("$", "", StringComparison.Ordinal));
                else
                    book.Model.AddTable(SheetTable(book, line[0]));
                return true;
            case "out-of-model":
                book.Model.Remove(Table(book, line[0]));
                return true;
            case "refresh-model":
                if (line.Words.Count > 0)
                    Table(book, line[0]).Refresh();
                else
                {
                    try
                    {
                        book.Model.Refresh();
                    }
                    catch (InvalidOperationException)
                    {
                        // Excel's object model says nothing of what keeps the model from being refreshed.
                    }
                }
                return true;
            case "totals":
                SheetTable(book, line[0]).ShowTotals = true;
                return true;
            case "no-headers":
                SheetTable(book, line[0]).ShowHeaders = false;
                return true;
            case "empty":
                sheet.ClearCells(line[0], CellClear.Contents);
                return true;
            // What Excel's object model has no words for: only behind "given".
            case "column":
                Table(book, line[0]).AddColumn(line[1], line[2]);
                return true;
            case "hierarchy":
                Table(book, line[0]).AddHierarchy(line[1], [.. line.Words.Skip(2).Select(w => Table(book, line[0])[w]!)]);
                return true;
            case "dates":
                Column(book, line[0]).Table.DateColumn = Column(book, line[0]);
                return true;
            case "look":
                {
                    var column = Column(book, line[0]);
                    column.Format = line.Get("format") ?? column.Format;
                    column.Hidden = line.Flag("hidden") ?? column.Hidden;
                    column.Category = line.Get("category") ?? column.Category;
                    column.Description = line.Get("about") ?? column.Description;
                    column.SortBy = line.Get("sort") is { } other ? column.Table[other]! : column.SortBy;
                    return true;
                }
            case "relate":
                book.Model.Relate(Column(book, line[0]), Column(book, line[1])).Active = line.Words.Count < 3;
                return true;
            case "unrelate":
                book.Model.Remove(Relationship(book, line));
                return true;
            case "relation-active":
                Relationship(book, line).Active = line[2] == "1";
                return true;
            case "measure":
                Table(book, line[0]).AddMeasure(line[1], line[2]).Description = line.Get("about") ?? "";
                return true;
            case "measure-formula":
                Measure(book, line[0]).Formula = line[1];
                return true;
            case "measure-name":
                Measure(book, line[0]).Name = line[1];
                return true;
            case "measure-delete":
                Measure(book, line[0]).Table.Remove(Measure(book, line[0]));
                return true;
            default:
                return false;
        }
    }

    // ---------------------------------------------------------------- Excel

    [SupportedOSPlatform("windows")]
    static dynamic ExcelMeasure(dynamic book, string name)
    {
        foreach (var measure in book.Model.ModelMeasures)
        {
            if ((string)measure.Name == name)
                return measure;
        }
        throw new COMException("no measure " + name);
    }

    [SupportedOSPlatform("windows")]
    static dynamic ExcelRelationship(dynamic book, MakeLine line)
    {
        foreach (var relationship in book.Model.ModelRelationships)
        {
            if ($"{relationship.ForeignKeyTable.Name}[{relationship.ForeignKeyColumn.Name}]" == line[0] && $"{relationship.PrimaryKeyTable.Name}[{relationship.PrimaryKeyColumn.Name}]" == line[1])
                return relationship;
        }
        throw new COMException("no relationship " + line.Source);
    }

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        if (!OperatingSystem.IsWindows())
            return false;
        try
        {
            return Told(book, sheet, line);
        }
        catch (ArgumentException e)
        {
            // What the model does not take comes as an argument that is wrong.
            throw new COMException(line.Source + ": " + e.Message);
        }
    }

    [SupportedOSPlatform("windows")]
    static dynamic ExcelTable(dynamic sheet, string name)
    {
        foreach (var table in sheet.ListObjects)
        {
            if ((string)table.Name == name)
                return table;
        }
        throw new COMException("no table " + name);
    }

    [SupportedOSPlatform("windows")]
    static bool Told(dynamic book, dynamic sheet, MakeLine line)
    {
        const int commandExcel = 7; // XlCmdType
        switch (line.Op)
        {
            case "to-model":
                book.Connections.Add2("WorksheetConnection_" + line[0], "", "WORKSHEET;" + book.FullName, line[0].Contains('!') ? line[0] : book.Name + "!" + line[0], commandExcel, true, false);
                return true;
            case "out-of-model":
                ModelExcel.Table(book, line[0]).SourceWorkbookConnection.Delete();
                return true;
            case "refresh-model":
                if (line.Words.Count > 0)
                    ModelExcel.Table(book, line[0]).Refresh();
                else
                    book.Model.Refresh();
                return true;
            case "totals":
                ExcelTable(sheet, line[0]).ShowTotals = true;
                return true;
            case "no-headers":
                ExcelTable(sheet, line[0]).ShowHeaders = false;
                return true;
            case "empty":
                sheet.Range[line[0]].ClearContents();
                return true;
            case "relate":
                {
                    dynamic from = ModelExcel.Column(book, line[0]), to = ModelExcel.Column(book, line[1]);
                    book.Model.ModelRelationships.Add(from, to);
                    // Columns of different types: there is no error, and the list has one more, but the model that is saved has none.
                    if ((int)from.DataType != (int)to.DataType)
                        throw new COMException("no relationship was made");
                    if (line.Words.Count > 2)
                        ExcelRelationship(book, line).Active = false;
                    return true;
                }
            case "unrelate":
                ExcelRelationship(book, line).Delete();
                return true;
            case "relation-active":
                ExcelRelationship(book, line).Active = line[2] == "1";
                return true;
            case "measure":
                ModelExcel.AddMeasure(book, new[] { line[0], line[1], line[2], "", line.Get("about") ?? "" });
                return true;
            case "measure-formula":
                ExcelMeasure(book, line[0]).Formula = ModelExcel.Local(book, line[1]);
                return true;
            case "measure-name":
                ExcelMeasure(book, line[0]).Name = line[1];
                return true;
            case "measure-delete":
                ExcelMeasure(book, line[0]).Delete();
                return true;
            default:
                return false;
        }
    }

    // ---------------------------------------------------------------- what a file says

    public override IEnumerable<string> Facts(ZipArchive file)
    {
        if (file.GetEntry("xl/model/item.data") is not { } part)
            yield break;
        using var bytes = new MemoryStream();
        using (var stream = part.Open())
            stream.CopyTo(bytes);
        // Under pivot tables (41) it is the same model again and again: only the measures Excel makes for them are of interest.
        var brief = file.Entries.Any(e => e.FullName.StartsWith("xl/pivotCache/", StringComparison.Ordinal));
        foreach (var fact in ModelFacts.Of(ModelFile.Read(bytes.ToArray())))
        {
            if (!brief || fact.StartsWith("measure ", StringComparison.Ordinal))
                yield return "model " + fact.Replace("\n", "\\n");
        }
        if (brief)
            yield break;
        if (Read(file, "xl/connections.xml") is { } connections)
        {
            foreach (var connection in connections.Elements())
            {
                var extension = connection.Descendants().FirstOrDefault(e => e.Name.LocalName == "connection" && e != connection);
                yield return $"connection {(string?)connection.Attribute("name")} kind {(string?)connection.Attribute("type")}" + (extension?.Elements().FirstOrDefault() is { } what ? $" {what.Name.LocalName} {string.Join(' ', what.Attributes().Select(a => a.Value))}" : "");
            }
        }
        foreach (var table in Read(file, "xl/workbook.xml")!.Descendants().Where(e => e.Name.LocalName == "modelTable"))
            yield return $"model table {(string?)table.Attribute("name")} by {(string?)table.Attribute("connection")}";
    }

    static XElement? Read(ZipArchive file, string name)
    {
        if (file.GetEntry(name) is not { } entry)
            return null;
        using var stream = entry.Open();
        return XDocument.Load(stream).Root;
    }
}
