using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Shared;

/// <summary>What a shared workbook says, in lines that are the same for Excel's file and the engine's: its cells and names, and its logs.</summary>
public static partial class HistoryFacts
{
    /// <summary>The cells that hold something, the names and the sheets of a workbook, each with what it holds.</summary>
    /// <param name="formats">Whether a cell says its format too.</param>
    public static SortedDictionary<string, string> Cells(Workbook book, bool formats)
    {
        var facts = new SortedDictionary<string, string>(StringComparer.Ordinal) { ["sheets"] = string.Join(", ", book.Sheets.Select(s => s.Name)) };
        foreach (var sheet in book.Sheets)
        {
            if (sheet.UsedRange is not { } used)
                continue;
            for (var r = used.Row; r <= used.LastRow; r++)
            {
                for (var c = used.Column; c <= used.LastColumn; c++)
                    Put(facts, $"{sheet.Name}!{new CellRef(r, c)}", sheet.Formula(r, c) ?? Text(sheet[r, c]), formats ? Look(sheet.Style(r, c)) : "");
            }
        }
        foreach (var name in book.Names.Where(n => !n.IsBuiltIn))
            facts["name " + (name.Sheet == null ? "" : name.Sheet.Name + "!") + name.Name] = name.Formula;
        return facts;
    }

    public static void Put(SortedDictionary<string, string> facts, string cell, string held, string look)
    {
        if (held.Length > 0 || look.Length > 0)
            facts[cell] = look.Length == 0 ? held : held + " [" + look + "]";
    }

    static string Look(CellFormat style) =>
        Look(style.NumberFormat(Culture.DeDE), style.Font.Bold, style.Font.Italic, style.Fill switch
        {
            { Pattern: FillPattern.Solid, Foreground: { } color } => style.Styles.Resolve(color),
            { Pattern: not (FillPattern.None or FillPattern.Solid) } fill => fill.Background is { } ground ? style.Styles.Resolve(ground) : 0xFFFFFF,
            _ => null,
        });

    /// <summary>What a cell's format says, as far as the scripts have to do with it: what a number looks like under it, bold, italic, the color of the cell.</summary>
    public static string Look(NumberFormat format, bool bold, bool italic, uint? fill) =>
        string.Join(" ", new[] { format.IsGeneral ? "" : format.Format(46380.520833, Culture.DeDE).Text, bold ? "bold" : "", italic ? "italic" : "", fill is { } color ? "#" + (color & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture) : "" }.Where(w => w.Length > 0));

    static string Text(CellValue value) => value.Kind switch
    {
        ValueKind.Number => value.Number.ToString("R", CultureInfo.InvariantCulture),
        ValueKind.Logical => value.Logical ? "TRUE" : "FALSE",
        ValueKind.Error => CellErrors.Text(value.Error),
        ValueKind.Text => value.Text,
        _ => "",
    };

    /// <summary>What a workbook holds otherwise than before: "cell Data!A5	500", without a value for what is gone.</summary>
    public static IEnumerable<string> Changed(SortedDictionary<string, string> before, SortedDictionary<string, string> after) =>
        before.Keys.Union(after.Keys).Order(StringComparer.Ordinal).Where(k => before.GetValueOrDefault(k) != after.GetValueOrDefault(k)).Select(k => ("cell " + k + "\t" + after.GetValueOrDefault(k)).TrimEnd('\t'));

    /// <summary>The saves of a file from one on: of each what its header says and its records, a line each, those within others behind two blanks.</summary>
    public static List<List<string>> Saves(byte[] file, int from)
    {
        using var zip = new ZipArchive(new MemoryStream(file), ZipArchiveMode.Read);
        var saves = new List<List<string>>();
        foreach (var (header, log) in Logs(zip).Skip(from))
        {
            var said = header.Attributes().Where(a => a.Name.LocalName is "minRId" or "maxRId" or "maxSheetId").Select(a => $"{a.Name.LocalName}={a.Value}").Order(StringComparer.Ordinal).ToList();
            said.Add("sheets=" + string.Join(",", header.Elements().First(e => e.Name.LocalName == "sheetIdMap").Elements().Select(e => (string?)e.Attribute("val"))));
            if (header.Elements().FirstOrDefault(e => e.Name.LocalName == "reviewedList") is { } reviewed)
                said.Add("reviewed=" + string.Join(",", reviewed.Elements().Select(e => (string?)e.Attribute("rId"))));
            saves.Add(["save " + string.Join(" ", said), .. Read(zip, log).Root!.Elements().Where(e => e.Name.LocalName != "rcv").SelectMany(Record)]);
        }
        return saves;
    }

    static IEnumerable<string> Record(XElement element)
    {
        var nested = element.Name.LocalName is "rrc" or "rm" ? element.Elements().ToList() : [];
        var bare = Bare(element);
        if (nested.Count > 0)
            bare.RemoveNodes();
        yield return "log " + Line(bare);
        foreach (var inner in nested)
            yield return "log   " + Line(Bare(inner));
    }

    static string Line(XElement element) => FileName().Replace(element.ToString(SaveOptions.DisableFormatting), "[Shared.xlsx]");

    /// <summary>An element without namespaces, and without what is another one each time.</summary>
    static XElement Bare(XElement element) => new(element.Name.LocalName,
        element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName != "guid" && a.Name.LocalName != "author").Select(a => a.Name.Namespace == XNamespace.Xml ? a : new XAttribute(a.Name.LocalName, a.Value)),
        element.Nodes().Select(n => n is XElement inner ? Bare(inner) : n));

    static XDocument Read(ZipArchive zip, string part)
    {
        using var stream = (zip.GetEntry(part.TrimStart('/')) ?? throw new InvalidDataException("The file has no " + part + ".")).Open();
        return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
    }

    const string Headers = "xl/revisions/revisionHeaders.xml";

    static List<(XElement Header, string Log)> Logs(ZipArchive zip)
    {
        var links = Read(zip, "xl/revisions/_rels/revisionHeaders.xml.rels").Root!.Elements().ToDictionary(e => (string)e.Attribute("Id")!, e => (string)e.Attribute("Target")!);
        return [.. Read(zip, Headers).Root!.Elements().Where(e => e.Name.LocalName == "header")
            .Select(h => (h, links[h.Attributes().First(a => a.Name.LocalName == "id").Value] is var target && target.StartsWith('/') ? target[1..] : "xl/revisions/" + target))];
    }

    /// <summary>How many times a file says it was saved.</summary>
    public static int Count(byte[] file)
    {
        using var zip = new ZipArchive(new MemoryStream(file), ZipArchiveMode.Read);
        return Logs(zip).Count;
    }

    /// <summary>
    /// The same file with other users and times in its history, those of a block's turns: Excel writes the one of its own.
    /// </summary>
    /// <param name="turns">Which turn each save of the file was: 0 is when the workbook was shared.</param>
    public static byte[] Told(byte[] file, HistoryBlock block, List<int> turns)
    {
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        return With(file, name => name == Headers, (_, text) =>
        {
            var document = XDocument.Parse(text, LoadOptions.PreserveWhitespace);
            foreach (var (header, turn) in document.Root!.Elements(main + "header").Zip(turns))
            {
                header.SetAttributeValue("userName", turn == 0 ? HistoryBlock.Host : block.Turns[turn - 1].User);
                header.SetAttributeValue("dateTime", HistoryBlock.Time(turn).ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture));
            }
            return document.ToString(SaveOptions.DisableFormatting);
        });
    }

    /// <summary>A file of the engine's with the logs Excel wrote for the same changes in place of its own: what the engine makes of Excel's history.</summary>
    /// <param name="saves">The facts of the saves after the first one (see <see cref="Saves"/>).</param>
    public static byte[] WithLogs(byte[] file, List<List<string>> saves)
    {
        List<string> parts;
        using (var zip = new ZipArchive(new MemoryStream(file), ZipArchiveMode.Read))
            parts = [.. Logs(zip).Select(l => l.Log)];
        return With(file, name => parts.IndexOf(name) > 0 || name == Headers, (name, text) =>
        {
            if (name == Headers)
            {
                var document = XDocument.Parse(text, LoadOptions.PreserveWhitespace);
                foreach (var (header, save) in document.Root!.Elements().Skip(1).Zip(saves))
                {
                    foreach (var number in new[] { "minRId", "maxRId" })
                        header.SetAttributeValue(number, save[0].Split(' ').FirstOrDefault(w => w.StartsWith(number + "=", StringComparison.Ordinal))?[(number.Length + 1)..]);
                }
                return document.ToString(SaveOptions.DisableFormatting);
            }
            var log = new StringBuilder("<revisions xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            string? open = null;
            var lines = saves[parts.IndexOf(name) - 1].Where(l => l.StartsWith("log ", StringComparison.Ordinal)).Select(l => l[4..]).ToList();
            for (var i = 0; i < lines.Count; i++)
            {
                var inner = i + 1 < lines.Count && lines[i + 1].StartsWith("  ", StringComparison.Ordinal);
                if (lines[i].StartsWith("  ", StringComparison.Ordinal))
                {
                    log.Append(lines[i].Trim());
                    if (!inner)
                    {
                        log.Append(open);
                        open = null;
                    }
                }
                else if (inner)
                {
                    log.Append(lines[i][..^2]).Append('>');
                    open = "</" + lines[i][1..lines[i].IndexOf(' ')] + ">";
                }
                else
                    log.Append(lines[i]);
            }
            return log.Append("</revisions>").ToString();
        });
    }

    static byte[] With(byte[] file, Func<string, bool> which, Func<string, string, string> change)
    {
        using var buffer = new MemoryStream();
        buffer.Write(file);
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            foreach (var name in zip.Entries.Select(e => e.FullName).Where(which).ToList())
            {
                var entry = zip.GetEntry(name)!;
                string text;
                using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                    text = reader.ReadToEnd();
                entry.Delete();
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(change(name, text));
            }
        }
        return buffer.ToArray();
    }

    /// <summary>A line of the list of changes: number, who, what, sheet, place, new and old value, what it did, to which.</summary>
    public static string Listed(IEnumerable<string> fields) => ("list " + string.Join("\t", fields.Select(f => f.Replace("\n", "\\n", StringComparison.Ordinal).Replace("\t", "\\t", StringComparison.Ordinal)))).TrimEnd('\t');

    [GeneratedRegex(@"\[[^\]\[]*\.xlsx\]")]
    private static partial Regex FileName();
}
