using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// What a saved workbook says about its pivot tables, read from its parts without the engine's pivot model (so that
/// the facts do not share the model's mistakes): for each pivot table its sheet and name, its location, the lines of
/// its row and column items, its fields, and the cells it covers with their values and number formats. Texts of
/// cells are kept as hashes where the workbook is not ours (the corpus), whole where it is.
/// </summary>
public sealed class PivotFacts
{
    public List<TableFacts> Tables { get; set; } = [];

    /// <summary>The sheet a script's questions stand on: formulas about the pivot tables, one below the other.</summary>
    public const string Questions = "Questions";

    /// <summary>The values of the questions' formulas, in their order; null where there are none.</summary>
    public List<string>? Answers { get; set; }

    public sealed class TableFacts
    {
        public string Sheet { get; set; } = "";
        public string Name { get; set; } = "";
        /// <summary>ref firstHeaderRow firstDataRow firstDataCol rowPageCount colPageCount.</summary>
        public string Location { get; set; } = "";
        public List<string> RowItems { get; set; } = [];
        public List<string> ColItems { get; set; } = [];
        /// <summary>Each pivot field: its axis, flags and its items in order.</summary>
        public List<string> Fields { get; set; } = [];
        /// <summary>rows, columns, pages and data fields: "rows 1,-2", "data 4:sum:Sum of Amount".</summary>
        public List<string> Layout { get; set; } = [];
        /// <summary>"A3 s:Row Labels", "B4 n:17.5 | 0.00": every cell of the table and its filters that holds something.</summary>
        public List<string> Cells { get; set; } = [];
        /// <summary>Cells with a pivot button or an indent: "A3 button", "A5 indent 1".</summary>
        public List<string> Styles { get; set; } = [];
    }

    static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>Reads the facts of a workbook's file.</summary>
    public static PivotFacts Read(byte[] file, bool hashTexts)
    {
        var facts = new PivotFacts();
        using var zip = new ZipArchive(new MemoryStream(file, false), ZipArchiveMode.Read);
        XDocument? Part(string name)
        {
            var entry = zip.GetEntry(name.TrimStart('/'));
            if (entry == null)
                return null;
            using var stream = entry.Open();
            return XDocument.Load(stream);
        }
        List<(string Id, string Type, string Target)> Rels(string part)
        {
            var folder = part[..(part.LastIndexOf('/') + 1)];
            var rels = Part(folder + "_rels/" + part[(part.LastIndexOf('/') + 1)..] + ".rels");
            if (rels == null)
                return [];
            return rels.Root!.Elements(Relationships + "Relationship")
                .Where(r => (string?)r.Attribute("TargetMode") != "External")
                .Select(r => ((string?)r.Attribute("Id") ?? "", (string?)r.Attribute("Type") ?? "", Resolve(folder, (string?)r.Attribute("Target") ?? ""))).ToList();
        }
        var main = Rels("/").FirstOrDefault(r => r.Type.EndsWith("/officeDocument", StringComparison.Ordinal)).Target;
        if (main == null || Part(main) is not { } workbook)
            return facts;
        using var book = FreeSlate.Workbook.Open(file);
        var x = workbook.Root!.Name.Namespace;
        var bookRels = Rels(main);
        foreach (var sheet in workbook.Root.Element(x + "sheets")?.Elements(x + "sheet") ?? [])
        {
            var id = sheet.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
            var target = bookRels.FirstOrDefault(r => r.Id == id).Target;
            if (target == null)
                continue;
            var sheetName = (string?)sheet.Attribute("name") ?? "";
            var engineSheet = book.Sheet(sheetName);
            foreach (var pivot in Rels(target).Where(r => r.Type.EndsWith("/pivotTable", StringComparison.Ordinal)).OrderBy(r => r.Target, StringComparer.Ordinal))
            {
                if (Part(pivot.Target) is not { } definition)
                    continue;
                var table = Table(definition, sheetName, hashTexts);
                if (engineSheet != null)
                    Cells(table, definition, engineSheet, hashTexts);
                facts.Tables.Add(table);
            }
        }
        if (book.Sheet(Questions) is { } questions)
        {
            facts.Answers = [];
            for (var r = 0; !questions[r, 0].IsEmpty || questions.HasFormula(r, 0); r++)
                facts.Answers.Add(Value(questions[r, 0], hashTexts));
        }
        facts.Tables.Sort((a, b) => string.CompareOrdinal(a.Sheet + "\n" + a.Name, b.Sheet + "\n" + b.Name));
        return facts;
    }

    static string Resolve(string folder, string target)
    {
        var parts = new List<string>((target.StartsWith('/') ? "" : folder).Split('/', StringSplitOptions.RemoveEmptyEntries));
        foreach (var segment in Uri.UnescapeDataString(target).Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (segment == "..")
            {
                if (parts.Count > 0)
                    parts.RemoveAt(parts.Count - 1);
            }
            else if (segment != ".")
                parts.Add(segment);
        }
        return "/" + string.Join('/', parts);
    }

    static TableFacts Table(XDocument definition, string sheet, bool hashTexts)
    {
        var root = definition.Root!;
        var x = root.Name.Namespace;
        var table = new TableFacts { Sheet = sheet, Name = (string?)root.Attribute("name") ?? "" };
        if (root.Element(x + "location") is { } location)
            table.Location = string.Join(" ", new[] { "ref", "firstHeaderRow", "firstDataRow", "firstDataCol", "rowPageCount", "colPageCount" }
                .Select(a => (string?)location.Attribute(a) ?? (a.EndsWith("PageCount", StringComparison.Ordinal) ? "0" : "?")));
        table.RowItems = Lines(root.Element(x + "rowItems"));
        table.ColItems = Lines(root.Element(x + "colItems"));
        foreach (var field in root.Element(x + "pivotFields")?.Elements(x + "pivotField") ?? [])
        {
            var text = new StringBuilder();
            text.Append((string?)field.Attribute("axis") ?? "-");
            if ((string?)field.Attribute("dataField") is "1" or "true")
                text.Append(" data");
            foreach (var item in field.Element(x + "items")?.Elements(x + "item") ?? [])
            {
                text.Append(' ');
                text.Append((string?)item.Attribute("t") is { } type && type != "data" ? type : (string?)item.Attribute("x") ?? "?");
                foreach (var flag in new[] { "h", "sd", "m", "s", "f", "c", "d" })
                {
                    if ((string?)item.Attribute(flag) is { } value)
                        text.Append(',').Append(flag).Append('=').Append(value is "true" ? "1" : value is "false" ? "0" : value);
                }
            }
            table.Fields.Add(text.ToString());
        }
        string Fields(string name) => string.Join(",", root.Element(x + name)?.Elements(x + "field").Select(f => (string?)f.Attribute("x") ?? "?") ?? []);
        table.Layout.Add("rows " + Fields("rowFields"));
        table.Layout.Add("columns " + Fields("colFields"));
        table.Layout.Add("pages " + string.Join(",", root.Element(x + "pageFields")?.Elements(x + "pageField")
            .Select(f => (string?)f.Attribute("fld") + ((string?)f.Attribute("item") is { } item ? "=" + item : "")) ?? []));
        foreach (var data in root.Element(x + "dataFields")?.Elements(x + "dataField") ?? [])
            table.Layout.Add($"data {(string?)data.Attribute("fld")}:{(string?)data.Attribute("subtotal") ?? "sum"}:{(string?)data.Attribute("showDataAs") ?? "normal"}:{Name((string?)data.Attribute("name"), hashTexts)}");
        return table;
    }

    /// <summary>A data field's name; hashed where texts are, for it is the workbook's text.</summary>
    static string? Name(string? name, bool hashTexts) => name != null && hashTexts ? "#" + Hash(name) : name;

    static List<string> Lines(XElement? items)
    {
        var lines = new List<string>();
        foreach (var i in items?.Elements().Where(e => e.Name.LocalName == "i") ?? [])
        {
            var text = new StringBuilder();
            if ((string?)i.Attribute("t") is { } type && type != "data")
                text.Append(type).Append(' ');
            if ((string?)i.Attribute("r") is { } r && r != "0")
                text.Append("r=").Append(r).Append(' ');
            if ((string?)i.Attribute("i") is { } index && index != "0")
                text.Append("i=").Append(index).Append(' ');
            text.Append(string.Join(".", i.Elements().Where(e => e.Name.LocalName == "x").Select(e => (string?)e.Attribute("v") ?? "0")));
            lines.Add(text.ToString().TrimEnd());
        }
        return lines;
    }

    /// <summary>The cells of the table and of its filters above it that hold something.</summary>
    static void Cells(TableFacts table, XDocument definition, Worksheet sheet, bool hashTexts)
    {
        var root = definition.Root!;
        var location = root.Element(root.Name.Namespace + "location");
        if ((string?)location?.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
            return;
        var pageRows = int.TryParse((string?)location!.Attribute("rowPageCount"), out var pr) ? pr : 0;
        var pageColumns = int.TryParse((string?)location.Attribute("colPageCount"), out var pc) ? pc : 0;
        var top = Math.Max(0, range.Row - (pageRows > 0 ? pageRows + 1 : 0));
        var right = Math.Max(range.LastColumn, range.Column + 3 * pageColumns);
        for (var r = top; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= right; c++)
            {
                var value = sheet[r, c];
                var format = sheet.Style(r, c);
                if (!value.IsEmpty)
                {
                    var cell = new CellRef(r, c) + " " + Value(value, hashTexts);
                    if (format.NumberFormatCode is { } code && code != "General")
                        cell += " | " + code;
                    table.Cells.Add(cell);
                }
                if (format.PivotButton)
                    table.Styles.Add(new CellRef(r, c) + " button");
                if (format.Alignment.Indent > 0)
                    table.Styles.Add(new CellRef(r, c) + " indent " + format.Alignment.Indent.ToString(CultureInfo.InvariantCulture));
            }
        }
    }

    public static string Value(CellValue value, bool hashTexts) => value.Kind switch
    {
        ValueKind.Number => "n:" + value.Number.ToString("R", CultureInfo.InvariantCulture),
        ValueKind.Text => hashTexts ? "s#" + Hash(value.Text) : "s:" + value.Text,
        ValueKind.Logical => value.Logical ? "b:1" : "b:0",
        ValueKind.Error => "e:" + value.Error.Text(),
        _ => "?",
    };

    public static string Hash(string text) => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)))[..12];

    public static readonly JsonSerializerOptions Json = new()
    {
        WriteIndented = true,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
    };
}
