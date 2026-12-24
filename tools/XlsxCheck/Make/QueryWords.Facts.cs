using System.Buffers.Binary;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formulas;

namespace XlsxCheck.Make;

// What a file with queries or connections says of them, of what they fill, and of all cells: nothing else does in these checks.
public sealed partial class QueryWords
{
    /// <summary>
    /// The queries as their document has them, the connections, the tables and ranges with what fills each column, the records
    /// of pivot tables filled from outside, and what each cell holds. A sheet "Noted" has the file also tell what became of
    /// the queries when they were loaded, which Excel writes down some seconds later. No fact names a folder.
    /// </summary>
    public override IEnumerable<string> Facts(ZipArchive file)
    {
        const string main = "xl/workbook.xml";
        var relations = MakeFacts.Relations(file, main);
        var queries = relations.Values.Where(r => r.Type.EndsWith("/customXml", StringComparison.Ordinal)).Select(r => MakeFacts.Xml(file, r.Target)).FirstOrDefault(r => r?.Name.LocalName == "DataMashup");
        var connections = Part(file, relations, "connections");
        if (queries == null && connections == null)
            return [];
        var facts = new List<string>();
        var sheets = Named(MakeFacts.Xml(file, main)!, "sheets").Elements().Select(e => (Name: (string?)e.Attribute("name") ?? "", Rel: Rel(e))).ToList();
        if (queries != null)
            facts.AddRange(OfQueries(queries, sheets.Exists(s => s.Name == "Noted")));
        var known = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var connection in Named(connections, "connection"))
        {
            known[(string?)connection.Attribute("id") ?? ""] = (string?)connection.Attribute("name") ?? "";
            var said = new XElement(connection);
            said.SetAttributeValue("id", null);
            foreach (var place in said.Descendants().Attributes().Where(a => a.Name.LocalName is "url" or "sourceFile"))
                place.Value = Name(place.Value);
            // The set of characters a program's Windows has for files of DOS and others is no setting of the script's.
            facts.Add("connection " + MakeFacts.Canonical(said));
        }
        foreach (var part in relations.Values.Where(r => r.Type.EndsWith("/pivotCacheDefinition", StringComparison.Ordinal)).Select(r => r.Target))
        {
            var cache = MakeFacts.Xml(file, part)!;
            var source = Named(cache, "cacheSource").First();
            // What the cache of a table on the data model says is told elsewhere (ModelPivotWords); it has no records.
            if (source.Attribute("connectionId") is not { } id || known.GetValueOrDefault(id.Value) == "ThisWorkbookDataModel")
                continue;
            var records = MakeFacts.Relations(file, part).Values.FirstOrDefault(r => r.Type.EndsWith("/pivotCacheRecords", StringComparison.Ordinal)).Target is { } kept ? MakeFacts.Xml(file, kept) : null;
            facts.AddRange(Records(cache, records).Select(f => $"records of {known.GetValueOrDefault(id.Value, "?")}: {f}"));
        }
        var looks = Named(Part(file, relations, "styles"), "dxfs").Elements().Select(Look).ToList();
        var texts = Part(file, relations, "sharedStrings")?.Elements().Where(e => e.Name.LocalName == "si")
            .Select(e => Named(e, "r").Any() ? MakeFacts.Canonical(e) : Quoted(string.Concat(e.Descendants().Where(t => t.Name.LocalName == "t").Select(t => t.Value)))).ToList() ?? [];
        foreach (var (name, rel) in sheets)
        {
            var part = relations[rel].Target;
            var related = MakeFacts.Relations(file, part);
            foreach (var table in related.Values.Where(r => r.Type.EndsWith("/table", StringComparison.Ordinal)))
                facts.AddRange(OfTable(file, table.Target, looks, known).Select(f => $"{name}: {f}"));
            foreach (var range in related.Values.Where(r => r.Type.EndsWith("/queryTable", StringComparison.Ordinal)))
                facts.Add($"{name}: range {Filling(MakeFacts.Xml(file, range.Target)!, known, [])}");
            if (MakeFacts.Xml(file, part) is { } root)
                facts.AddRange(Cells(root, texts).Select(f => $"{name}: {f}"));
        }
        return facts;
    }

    /// <summary>
    /// The fields of a pivot table's records and what each record holds. Excel lists the values of every field whose records
    /// come from outside and has the records name them by their numbers, the engine only those of fields that show items.
    /// </summary>
    static IEnumerable<string> Records(XElement cache, XElement? records)
    {
        var fields = Named(cache, "cacheFields").Elements().ToList();
        var items = fields.ConvertAll(f => Named(f, "sharedItems").Elements().Select(i => MakeFacts.Canonical(i)).ToList());
        foreach (var field in fields)
        {
            var said = new XElement(field);
            Named(said, "sharedItems").Elements().Remove();
            yield return MakeFacts.Canonical(said);
        }
        foreach (var record in records?.Elements() ?? [])
            yield return string.Join(' ', record.Elements().Select((value, i) => value.Name.LocalName == "x" ? items[i][int.Parse((string)value.Attribute("v")!, Invariant)] : MakeFacts.Canonical(value)));
    }

    static XElement? Part(ZipArchive file, Dictionary<string, MakeFacts.Relation> relations, string kind) =>
        relations.Values.FirstOrDefault(r => r.Type.EndsWith("/" + kind, StringComparison.Ordinal)).Target is { } part ? MakeFacts.Xml(file, part) : null;

    static IEnumerable<XElement> Named(XElement? root, string name) => root?.Elements().Where(e => e.Name.LocalName == name) ?? [];

    static string Rel(XElement element) => element.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value ?? "";

    static string Quoted(string text) => $"'{text.Replace("\r", "", StringComparison.Ordinal).Replace("\n", "\\n", StringComparison.Ordinal).Replace("\t", "\\t", StringComparison.Ordinal)}'";

    // ---------------------------------------------------------------- queries

    /// <summary>What is noted of a query that no two loads have alike, or that says nothing of what was loaded.</summary>
    static readonly HashSet<string> Unsaid = ["QueryID", "FillLastUpdated", "RelationshipInfoContainer", "FillStatus", "LoadedToAnalysisServices"];

    static IEnumerable<string> OfQueries(XElement part, bool noted)
    {
        var bytes = Convert.FromBase64String(part.Value);
        var at = 4;
        byte[] Next()
        {
            var length = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(at));
            at += 4 + length;
            return bytes[(at - length)..at];
        }
        var (package, permissions, metadata) = (Next(), Next(), Next());
        using var zip = new ZipArchive(new MemoryStream(package));
        using (var reader = new StreamReader(zip.GetEntry("Formulas/Section1.m")!.Open()))
        {
            foreach (var member in reader.ReadToEnd().Split("\r\n\r\n", StringSplitOptions.RemoveEmptyEntries))
                yield return "query " + member.Replace("\r", "", StringComparison.Ordinal).Replace("\n", "\\n", StringComparison.Ordinal);
        }
        using (var reader = zip.GetEntry("Config/Package.xml")!.Open())
            yield return $"queries for {Named(XDocument.Load(reader).Root, "Culture").FirstOrDefault()?.Value}";
        yield return $"queries {string.Join(' ', XDocument.Load(new MemoryStream(permissions)).Root!.Elements().Select(e => $"{e.Name.LocalName}={e.Value}"))}";
        if (!noted)
            yield break;
        foreach (var item in XDocument.Load(new MemoryStream(metadata, 8, BinaryPrimitives.ReadInt32LittleEndian(metadata.AsSpan(4)))).Descendants().Where(e => e.Name.LocalName == "Item"))
        {
            var entries = item.Descendants().Where(e => e.Name.LocalName == "Entry").Select(e => (Type: (string?)e.Attribute("Type") ?? "", Value: (string?)e.Attribute("Value"))).Where(e => !Unsaid.Contains(e.Type)).ToList();
            if (entries.Count > 0)
                yield return $"noted {Uri.UnescapeDataString(item.Descendants().First(e => e.Name.LocalName == "ItemPath").Value)}: {string.Join(' ', entries.OrderBy(e => e.Type, StringComparer.Ordinal).Select(e => $"{e.Type}={e.Value}"))}";
        }
    }

    // ---------------------------------------------------------------- tables and ranges

    static IEnumerable<string> OfTable(ZipArchive file, string part, List<string> looks, Dictionary<string, string> connections)
    {
        var root = MakeFacts.Xml(file, part)!;
        var name = (string?)root.Attribute("displayName");
        string Dressed(XElement element, params ReadOnlySpan<string> attributes)
        {
            var said = "";
            foreach (var attribute in attributes)
            {
                if (int.TryParse((string?)element.Attribute(attribute), NumberStyles.None, Invariant, out var id) && id < looks.Count && looks[id].Length > 0)
                    said += $" {attribute[..^5]}{looks[id]}";
            }
            return said;
        }
        // The format of all data, which Excel notes where the columns are alike, says nothing theirs do not.
        yield return $"table {name} {(string?)root.Attribute("ref")}"
            + string.Concat(root.Attributes().Where(a => a.Name.LocalName is "headerRowCount" or "totalsRowCount" or "insertRow" or "tableType").OrderBy(a => a.Name.LocalName, StringComparer.Ordinal).Select(a => $" {a.Name.LocalName}={a.Value}"))
            + Dressed(root, "headerRowDxfId", "totalsRowDxfId");
        foreach (var element in root.Elements().Where(e => e.Name.LocalName is "autoFilter" or "sortState" or "tableStyleInfo"))
            yield return $"table {name} {MakeFacts.Canonical(element)}";
        var columns = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var column in Named(root, "tableColumns").Elements())
        {
            var (id, called) = ((string?)column.Attribute("id") ?? "", (string?)column.Attribute("name") ?? "");
            columns[id] = called;
            yield return $"table {name}[{called}]{((string?)column.Attribute("uniqueName") is { } own ? own == id ? " own name" : " known as " + own : "")}"
                + string.Concat(column.Attributes().Where(a => a.Name.LocalName is "queryTableFieldId" or "totalsRowFunction" or "totalsRowLabel").OrderBy(a => a.Name.LocalName, StringComparer.Ordinal).Select(a => $" {a.Name.LocalName}={a.Value}"))
                + string.Concat(column.Elements().Where(e => e.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula").Select(e => " " + MakeFacts.Canonical(e))) + Dressed(column, "headerRowDxfId", "dataDxfId", "totalsRowDxfId");
        }
        foreach (var filling in MakeFacts.Relations(file, part).Values.Where(r => r.Type.EndsWith("/queryTable", StringComparison.Ordinal)))
            yield return $"table {name} {Filling(MakeFacts.Xml(file, filling.Target)!, connections, columns)}";
    }

    /// <summary>The part of what fills a table or a range, with names in the place of numbers.</summary>
    static string Filling(XElement part, Dictionary<string, string> connections, Dictionary<string, string> columns)
    {
        var said = new XElement(part);
        said.SetAttributeValue("connectionId", connections.GetValueOrDefault((string?)part.Attribute("connectionId") ?? "", "?"));
        foreach (var column in said.Descendants().Attributes().Where(a => a.Name.LocalName == "tableColumnId"))
            column.Value = columns.GetValueOrDefault(column.Value, "?");
        return MakeFacts.Canonical(said);
    }

    /// <summary>
    /// A column's format in the way both write it: without what is plain anyway, and the formats of dates that follow the
    /// computer's settings in the words of the English Excel (Excel names their numbers in its own language there).
    /// </summary>
    static string Look(XElement format)
    {
        var plain = new XElement(format);
        foreach (var fill in plain.Descendants().Where(e => e.Name.LocalName == "patternFill" && (string?)e.Attribute("patternType") is null or "solid").ToList())
        {
            fill.SetAttributeValue("patternType", null);
            if (Named(fill, "bgColor").Any())
                Named(fill, "fgColor").Remove();
        }
        foreach (var number in Named(plain, "numFmt").ToList())
        {
            switch ((string?)number.Attribute("numFmtId"))
            {
                case "0":
                    number.Remove();
                    break;
                case "14" or "19":
                    number.SetAttributeValue("formatCode", "m/d/yyyy");
                    break;
                case "22" or "27":
                    number.SetAttributeValue("formatCode", "m/d/yyyy h:mm");
                    break;
            }
        }
        // A whole font, as Excel writes one where a table's columns are not known again, is the parts in which it is not the workbook's.
        foreach (var font in Named(plain, "font").Where(f => Named(f, "name").Any() && Named(f, "sz").Any()))
            font.Elements().Where(e => MakeFacts.Canonical(e) is "<i val=0/>" or "<strike val=0/>" or "<condense val=0/>" or "<extend val=0/>" or "<outline val=0/>" or "<shadow val=0/>" or "<u val=none/>"
                or "<vertAlign val=baseline/>" or "<sz val=11/>" or "<color theme=1/>" or "<name val=Calibri/>" or "<family val=2/>" or "<scheme val=minor/>").Remove();
        foreach (var alignment in Named(plain, "alignment"))
            alignment.Attributes().Where(a => a.Value is "general" or "bottom" or "0").Remove();
        plain.Elements().Where(e => e.Name.LocalName is "border" or "font" or "alignment" && !e.HasElements && !e.HasAttributes).Remove();
        return plain.HasElements ? string.Concat(plain.Elements().Select(e => MakeFacts.Canonical(e))) : "";
    }

    // ---------------------------------------------------------------- cells

    static IEnumerable<string> Cells(XElement sheet, List<string> texts)
    {
        var shared = new Dictionary<string, (string Text, CellRef At)>(StringComparer.Ordinal);
        foreach (var row in Named(sheet, "sheetData").Elements())
        {
            var said = new List<string>();
            foreach (var cell in row.Elements())
            {
                var at = CellRef.Parse((string)cell.Attribute("r")!);
                var value = Named(cell, "v").FirstOrDefault()?.Value;
                var shown = (string?)cell.Attribute("t") switch
                {
                    "s" => int.Parse(value ?? "0", Invariant) is var index && index < texts.Count ? texts[index] : "?",
                    "inlineStr" => Quoted(string.Concat(cell.Descendants().Where(e => e.Name.LocalName == "t").Select(e => e.Value))),
                    "str" => Quoted(value ?? ""),
                    "b" => value is "1" or "true" ? "TRUE" : "FALSE",
                    _ => double.TryParse(value, NumberStyles.Float, Invariant, out var number) ? number.ToString("G13", Invariant) : value,
                };
                string? formula = null;
                if (Named(cell, "f").FirstOrDefault() is { } written)
                {
                    formula = written.Value;
                    // Of cells a formula was filled into, Excel writes it for the first alone.
                    if ((string?)written.Attribute("t") == "shared" && (string?)written.Attribute("si") is { } group)
                    {
                        if (formula.Length > 0)
                            shared[group] = (formula, at);
                        else if (shared.TryGetValue(group, out var first))
                            formula = FormulaWriter.Write(FormulaParser.Parse(first.Text, first.At.Row, first.At.Column), at.Row, at.Column);
                    }
                }
                if (formula != null || shown != null)
                    said.Add($"{CellRef.ColumnName(at.Column)} {(formula != null ? $"={formula} -> " : "")}{shown}");
            }
            if (said.Count > 0)
                yield return $"row {(string?)row.Attribute("r")} holds {string.Join(" | ", said)}";
        }
    }
}
