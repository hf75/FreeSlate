using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Make;

// XML maps: xml-map orders.xsd root=orders name=Shop append=1 adjust=0 format=0 filter=0 errors=1 adds a map of a file in the
// folder xml beside the scripts; xml-set changes the last one, or map=Name; xml-bind B1 /orders/shop repeat=1 ns="xmlns:s='u'",
// xml-unbind B1, xml-import orders.xml overwrite=0 say=H1 (what came of it goes into H1), xml-table B2 list.xml (without a map),
// xml-delete-map Name. make-table A5:E6, show-totals A5 1 and filter-table A5 3 7 are for tables.
public sealed partial class ToolWords
{
    static string XmlFile(string name) => Path.Combine(Repo.Corpus, "questions", "make", "xml", name);

    static readonly string[] results = ["success", "truncated", "validation failed"];

    static bool Mapped(Workbook book, Worksheet sheet, MakeLine line)
    {
        XmlMap Map() => line.Get("map") is { } name ? book.XmlMaps[name] ?? throw new InvalidOperationException($"There is no map {name}.") : book.XmlMaps[^1];
        void Set(XmlMap map)
        {
            if (line.Get("name") is { } name)
                map.Name = name;
            if (line.Flag("append") is { } append)
                map.AppendOnImport = append;
            if (line.Flag("adjust") is { } adjust)
                map.AdjustColumnWidth = adjust;
            if (line.Flag("format") is { } format)
                map.PreserveNumberFormatting = format;
            if (line.Flag("filter") is { } filter)
                map.PreserveColumnFilter = filter;
            if (line.Flag("errors") is { } errors)
                map.ShowValidationErrors = errors;
        }
        Table Of() => book.Tables.First(t => t.Sheet == sheet && t.Range.Contains(CellRef.Parse(line[0])));
        switch (line.Op)
        {
            case "xml-map":
                Set(book.XmlMaps.Add(File.ReadAllText(XmlFile(line[0])), line.Get("root")));
                return true;
            case "xml-set":
                Set(Map());
                return true;
            case "xml-bind":
                sheet.BindXml(line[0], Map(), line[1], line.Flag("repeat") ?? false, line.Get("ns"));
                return true;
            case "xml-unbind":
                sheet.UnbindXml(line[0]);
                return true;
            case "xml-import":
                {
                    var result = Map().Import(File.ReadAllText(XmlFile(line[0])), line.Flag("overwrite"));
                    book.Recalculate();
                    if (line.Get("say") is { } cell)
                        sheet.SetValue(CellRef.Parse(cell).Row, CellRef.Parse(cell).Column, results[(int)result]);
                    return true;
                }
            case "xml-table":
                sheet.ImportXml(line[0], File.ReadAllText(XmlFile(line[1])));
                return true;
            case "xml-delete-map":
                book.XmlMaps[line[0]]!.Delete();
                return true;
            case "make-table":
                sheet.AddTable(line[0]);
                return true;
            case "show-totals":
                Of().ShowTotals = line[1] == "1";
                return true;
            case "filter-table":
                Of().AutoFilter(int.Parse(line[1], Invariant), ColumnFilter.Equal([.. line.Words.Skip(2)]));
                return true;
        }
        return false;
    }

    static bool MappedExcel(dynamic book, dynamic sheet, MakeLine line)
    {
        dynamic Map() => line.Get("map") is { } name ? book.XmlMaps[name] : book.XmlMaps[book.XmlMaps.Count];
        void Set(dynamic map)
        {
            if (line.Get("name") is { } name)
                map.Name = name;
            if (line.Flag("append") is { } append)
                map.AppendOnImport = append;
            if (line.Flag("adjust") is { } adjust)
                map.AdjustColumnWidth = adjust;
            if (line.Flag("format") is { } format)
                map.PreserveNumberFormatting = format;
            if (line.Flag("filter") is { } filter)
                map.PreserveColumnFilter = filter;
            if (line.Flag("errors") is { } errors)
                map.ShowImportExportValidationErrors = errors;
        }
        switch (line.Op)
        {
            case "xml-map":
                Set(book.XmlMaps.Add(XmlFile(line[0]), line.Get("root") is { } root ? root : Type.Missing));
                return true;
            case "xml-set":
                Set(Map());
                return true;
            case "xml-bind":
                sheet.Range[line[0]].XPath.SetValue(Map(), line[1], line.Get("ns") is { } spaces ? spaces : Type.Missing, line.Flag("repeat") is { } repeat ? repeat : Type.Missing);
                return true;
            case "xml-unbind":
                sheet.Range[line[0]].XPath.Clear();
                return true;
            case "xml-import":
                {
                    var result = (int)Map().ImportXml(File.ReadAllText(XmlFile(line[0])), line.Flag("overwrite") is { } overwrite ? overwrite : Type.Missing);
                    Fit(book, Map());
                    sheet.Calculate();
                    if (line.Get("say") is { } cell)
                        sheet.Range[cell].Value2 = results[result];
                    return true;
                }
            case "xml-table":
                {
                    // The map comes back by reference, which the binder does not do for a member it knows by name alone.
                    object target = book;
                    var arguments = new object?[] { File.ReadAllText(XmlFile(line[1])), new DispatchWrapper(null), true, (object)sheet.Range[line[0]] };
                    var modifier = new ParameterModifier(4);
                    modifier[1] = true;
                    target.GetType().InvokeMember("XmlImportXml", BindingFlags.InvokeMethod, null, target, arguments, [modifier], System.Globalization.CultureInfo.GetCultureInfo("en-US"), null);
                    Fit(book, book.XmlMaps[book.XmlMaps.Count]);
                    return true;
                }
            case "xml-delete-map":
                book.XmlMaps[line[0]].Delete();
                return true;
            case "make-table":
                sheet.ListObjects.Add(1, sheet.Range[line[0]], Type.Missing, 1);
                return true;
            case "show-totals":
                sheet.Range[line[0]].ListObject.ShowTotals = line[1] == "1";
                return true;
            case "filter-table":
                sheet.Range[line[0]].ListObject.Range.AutoFilter(int.Parse(line[1], Invariant), line.Words.Skip(2).Select(w => (object)w).ToArray(), 7);
                return true;
        }
        return false;
    }

    /// <summary>
    /// An import makes columns no wider than two thirds of the screen, which an Excel without a window takes for none: it stops at
    /// the standard width. So the columns that may be adjusted are fitted once more, those of cells by themselves with the rest.
    /// </summary>
    static void Fit(dynamic book, dynamic map)
    {
        if (!(bool)map.AdjustColumnWidth)
            return;
        string name = map.Name;
        foreach (dynamic sheet in book.Worksheets)
        {
            var parts = new List<(int Column, dynamic Range)>();
            foreach (dynamic list in sheet.ListObjects)
            {
                for (var i = 1; i <= (int)list.ListColumns.Count; i++)
                    parts.Add((list.ListColumns[i].Range.Column, list.ListColumns[i].Range));
            }
            foreach (dynamic cell in sheet.UsedRange.Cells)
            {
                if (cell.ListObject == null && (string?)cell.XPath.Value is { Length: > 0 } && (string)cell.XPath.Map.Name == name)
                    parts.Add((cell.Column, cell));
            }
            foreach (var column in parts.GroupBy(p => p.Column))
            {
                var needed = column.Select(p =>
                {
                    p.Range.Columns.AutoFit();
                    return (p.Range, Width: (double)p.Range.ColumnWidth);
                }).OrderBy(p => p.Width).ToList();
                if (needed.Count > 1)
                    needed[^1].Range.Columns.AutoFit();
            }
        }
    }

    // ---------------------------------------------------------------- what the files say

    static IEnumerable<string> XmlFacts(ZipArchive file, List<(string Name, XElement Root)> sheets, Dictionary<string, string> parts)
    {
        if (Part(file, "xl/xmlMaps.xml") is not { } info)
            yield break;
        yield return $"xml namespaces {(string?)info.Attribute("SelectionNamespaces")}";
        foreach (var map in Children(info, "Map"))
        {
            var flags = map.Attributes().Where(a => a.Name.LocalName is not ("ID" or "Name" or "RootElement" or "SchemaID") && a.Value is "true" or "1").Select(a => a.Name.LocalName);
            yield return $"xml map {(string?)map.Attribute("ID")} \"{(string?)map.Attribute("Name")}\" root={(string?)map.Attribute("RootElement")} schema={(string?)map.Attribute("SchemaID")} {string.Join(' ', flags)}";
        }
        foreach (var schema in Children(info, "Schema"))
        {
            yield return $"xml schema {(string?)schema.Attribute("ID")} {(string?)schema.Attribute("Namespace")}";
            // What Excel makes of a document; a schema that was given stands as it was.
            if (schema.Elements().FirstOrDefault() is { } inner && inner.Descendants().Any(e => (string?)e.Attribute("nillable") == "true"))
            {
                foreach (var fact in SchemaFacts(inner, ""))
                    yield return $"xml schema {(string?)schema.Attribute("ID")}: {fact}";
            }
        }
        foreach (var (name, _) in sheets)
        {
            var part = parts[name];
            var folder = part[..part.LastIndexOf('/')];
            foreach (var relationship in Children(Part(file, $"{folder}/_rels/{part[(folder.Length + 1)..]}.rels"), "Relationship"))
            {
                var target = ((string)relationship.Attribute("Target")!).Replace("../", "xl/").TrimStart('/');
                var type = ((string)relationship.Attribute("Type")!).Split('/')[^1];
                if (type == "tableSingleCells")
                {
                    foreach (var cell in Children(Part(file, target), "singleXmlCell"))
                    {
                        var own = Children(cell, "xmlCellPr").First();
                        var said = Children(own, "xmlPr").First();
                        yield return $"{name}: xml cell {(string?)cell.Attribute("r")} name={(string?)own.Attribute("uniqueName")} map={(string?)said.Attribute("mapId")} {(string?)said.Attribute("xpath")} {(string?)said.Attribute("xmlDataType")}";
                    }
                }
                else if (type == "table" && Part(file, target) is { } table)
                {
                    yield return $"{name}: table {(string?)table.Attribute("id")} {(string?)table.Attribute("displayName")} {(string?)table.Attribute("ref")} type={(string?)table.Attribute("tableType")} waits={(string?)table.Attribute("insertRow")} filter={(string?)Children(table, "autoFilter").FirstOrDefault()?.Attribute("ref")} {string.Join(' ', Children(table, "autoFilter").Elements().Select(e => e.Name.LocalName + (string?)e.Attribute("colId")))}";
                    foreach (var column in Children(Children(table, "tableColumns").First(), "tableColumn"))
                    {
                        var said = Children(column, "xmlColumnPr").FirstOrDefault();
                        yield return $"{name}: {(string?)table.Attribute("displayName")} column \"{(string?)column.Attribute("name")}\" unique={(string?)column.Attribute("uniqueName")} {(said == null ? "" : $"map={(string?)said.Attribute("mapId")} {(string?)said.Attribute("xpath")} {(string?)said.Attribute("xmlDataType")}")}";
                    }
                }
            }
        }
    }

    static IEnumerable<string> SchemaFacts(XElement element, string path)
    {
        foreach (var child in element.Elements())
        {
            var inner = path;
            if (child.Name.LocalName is "element" or "attribute")
            {
                inner = $"{path}/{(child.Name.LocalName == "attribute" ? "@" : "")}{(string?)child.Attribute("name") ?? (string?)child.Attribute("ref")}";
                yield return $"{inner} {Regex.Replace((string?)child.Attribute("type") ?? "", "^.*:", "")} {string.Join(' ', child.Attributes().Where(a => a.Name.LocalName is not ("name" or "type" or "ref")).Select(a => $"{a.Name.LocalName}={a.Value}").Order(StringComparer.Ordinal))}".TrimEnd();
            }
            else if (child.Name.LocalName == "extension")
                yield return $"{path} text {Regex.Replace((string?)child.Attribute("base") ?? "", "^.*:", "")}";
            foreach (var fact in SchemaFacts(child, inner))
                yield return fact;
        }
    }
}
