using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// What the objects of sheets name, after an edit (measured with Excel 16 for form controls and for texts from cells): it
/// follows the cells as the references of formulas do, a cell taken out leaving #REF!. A reference that names no sheet
/// cannot follow its cell to another one, and is #REF! then too, whether the object goes along or not.
/// </summary>
static partial class ObjectEdits
{
    // ---------------------------------------------------------------- what objects name

    /// <summary>
    /// Rewrites what the objects of sheets name: the linked cells and entries of controls, the cell a shape shows the text
    /// of, the cells a picture shows. The rewriter is given a formula and its sheet, and gives null for one that stays.
    /// </summary>
    public static void Formulas(IEnumerable<Worksheet> sheets, Func<ParsedFormula, Worksheet, ParsedFormula?> rewrite)
    {
        foreach (var sheet in sheets)
        {
            if (sheet.Part == null)
                continue;
            string? Follow(string? text)
            {
                if (string.IsNullOrWhiteSpace(text) || FormulaParser.TryParse(text.TrimStart('='), 0, 0) is not { } parsed || rewrite(parsed, sheet) is not { } rewritten)
                    return null;
                var made = FormulaWriter.Write(rewritten, 0, 0);
                return (text[0] == '=' ? "=" : "") + (made.Contains('!') && !text.Contains('!') ? "#REF!" : made);
            }
            var changed = new List<KeptObject>();
            foreach (var kept in sheet.Objects.All)
            {
                var any = false;
                if (kept.ControlKind is { } kind)
                {
                    foreach (var name in new[] { "fmlaLink", "fmlaRange", "fmlaGroup", "fmlaTxbx" })
                    {
                        if (Follow(ControlProperties.Get(kept, kind, name)) is not { } text)
                            continue;
                        ControlProperties.Set(kept, kind, name, text);
                        any = true;
                    }
                }
                else
                {
                    foreach (var (name, legacy) in new[] { ("linkedCell", "FmlaLink"), ("listFillRange", "FmlaRange"), ("", "FmlaPict") })
                    {
                        if (Follow((name.Length > 0 ? (string?)kept.Properties?.Attribute(name) : null) ?? kept.Shape?.Field(legacy)) is not { } text)
                            continue;
                        if (name.Length > 0)
                            kept.Set(name, text, legacy, text);
                        else
                        {
                            kept.Shape!.Set(legacy, text);
                            kept.Changed("legacy");
                        }
                        any = true;
                    }
                }
                if (any)
                    changed.Add(kept);
            }
            SheetObjects.Save(sheet, changed);
            Drawn(sheet, sheet.DrawingPart, Follow);
            foreach (var chart in Shapes.ChartCanvas.Parts(sheet).ToList())
                Drawn(sheet, chart, Follow);
        }
    }

    /// <summary>The formulas in the sheet's drawing, or in that of a chart: a shape's textlink, the range of a picture of cells, the cell whose picture one shows (aif:imageFormula).</summary>
    static void Drawn(Worksheet sheet, string? part, Func<string?, string?> follow)
    {
        var book = sheet.Workbook;
        if (part == null || !Names(book.Package.ReadBytes(part, keep: true)) || book.Parts.Find(part) is not { } document)
            return;
        var changed = false;
        foreach (var attribute in document.Root!.Descendants().Attributes().Where(a => (a.Name.LocalName is "textlink" or "cellRange" || a.Name.LocalName == "formula" && a.Parent!.Name.LocalName == "imageFormula") && a.Value.Length > 0))
        {
            if (follow(attribute.Value) is not { } text)
                continue;
            attribute.Value = text;
            changed = true;
        }
        if (changed)
            book.Parts.Write(part, document);
    }

    /// <summary>Whether a drawing's markup names cells anywhere, looked for without reading it as XML: most do not.</summary>
    static bool Names(ReadOnlySpan<byte> markup)
    {
        foreach (var attribute in (ReadOnlySpan<string>)["textlink=\"", "cellRange=\"", "formula=\""])
        {
            var sought = Encoding.ASCII.GetBytes(attribute);
            for (var rest = markup; rest.IndexOf(sought) is >= 0 and var at;)
            {
                rest = rest[(at + sought.Length)..];
                if (rest.Length > 0 && rest[0] != '"')
                    return true;
            }
        }
        return false;
    }

    // ---------------------------------------------------------------- copies of sheets

    /// <summary>
    /// Gives the objects of a copied sheet numbers of their own, in a block no other sheet has, as Excel does: 1025 of the
    /// first sheet is 3073 on a third. Their names and the numbers in them stay (measured: Check Box 1 is Check Box 1 on
    /// the copy too).
    /// </summary>
    public static void Renumber(Worksheet copy)
    {
        var package = copy.Workbook.Package;
        LinkedPictures.Separate(copy);
        if (LegacyDrawing.PartOf(copy) is not { } part)
            return;
        var block = 1 + package.PartNames.Where(n => n.EndsWith(".vml", StringComparison.OrdinalIgnoreCase) && !n.Equals(part, StringComparison.OrdinalIgnoreCase))
            .SelectMany(n => LegacyDrawing.Blocks(Encoding.UTF8.GetString(package.ReadBytes(n)))).DefaultIfEmpty(0).Max();
        var text = Encoding.UTF8.GetString(package.ReadBytes(part));
        var ids = new Dictionary<int, int>();
        foreach (Match match in ShapeName().Matches(text))
        {
            if (int.TryParse(match.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out var id) && !ids.ContainsKey(id))
                ids[id] = 0;
        }
        // A drawing of more than one block goes on in the next.
        var first = ids.Count > 0 ? ids.Keys.Min() / LegacyDrawing.Block : 0;
        if (ids.Count == 0 || first == 0 || ids.Keys.Max() / LegacyDrawing.Block - first > 100 || block > 1 << 20)
            return;
        foreach (var id in ids.Keys.ToList())
            ids[id] = id + (block - first) * LegacyDrawing.Block;
        // The boxes of notes are counted anew where there is nothing else: they are named by it (measured).
        var notes = NoteBox.Ordered(copy);
        if (notes.Count == ids.Count && notes.TrueForAll(n => ids.ContainsKey(n.Id)))
        {
            for (var i = 0; i < notes.Count; i++)
                ids[notes[i].Id] = block * LegacyDrawing.Block + 1 + i;
        }
        string Given(string number) => int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var id) && ids.TryGetValue(id, out var made) ? made.ToString(CultureInfo.InvariantCulture) : number;
        text = ShapeName().Replace(text, m => m.Value[..^m.Groups[1].Length] + Given(m.Groups[1].Value));
        text = LegacyDrawing.IdMap().Replace(text, m => m.Value.Replace("\"" + m.Groups[1].Value + "\"",
            "\"" + string.Join(",", Enumerable.Range(block, ids.Keys.Max() / LegacyDrawing.Block - first + 1).Select(b => b.ToString(CultureInfo.InvariantCulture))) + "\"", StringComparison.Ordinal));
        package.Replace(part, Encoding.UTF8.GetBytes(text));
        foreach (var section in copy.Sections)
        {
            if (section.Markup is { } markup && markup.Contains("shapeId=\"", StringComparison.Ordinal))
                section.Markup = ShapeId().Replace(markup, m => "shapeId=\"" + Given(m.Groups[1].Value) + "\"");
        }
        var book = copy.Workbook;
        if (copy.DrawingPart is { } drawing && book.Parts.Find(drawing) is { } document)
        {
            var changed = false;
            foreach (var named in document.Root!.Descendants().Where(e => e.Name.LocalName == "cNvPr"))
            {
                if (named.Descendants().FirstOrDefault(e => e.Name.LocalName == "compatExt")?.Attribute("spid") is not { } spid || spid.Value.LastIndexOf('s') is not (>= 0 and var at))
                    continue;
                var made = Given(spid.Value[(at + 1)..]);
                if ((string?)named.Attribute("id") == spid.Value[(at + 1)..])
                    named.SetAttributeValue("id", made);
                spid.Value = spid.Value[..(at + 1)] + made;
                changed = true;
            }
            foreach (var spid in document.Root!.Descendants(Painting.LivePictures.A14 + "cameraTool").Attributes("spid"))
            {
                if (spid.Value.LastIndexOf('s') is >= 0 and var at)
                    (spid.Value, changed) = (spid.Value[..(at + 1)] + Given(spid.Value[(at + 1)..]), true);
            }
            if (changed)
                book.Parts.Write(drawing, document);
        }
        book.Parts.Renewed();
        copy.MarkupChanged();
    }

    [GeneratedRegex(@"_x0000_[si](\d{1,9})\b")]
    private static partial Regex ShapeName();

    [GeneratedRegex(@"\bshapeId=""(\d{1,9})""")]
    private static partial Regex ShapeId();
}
