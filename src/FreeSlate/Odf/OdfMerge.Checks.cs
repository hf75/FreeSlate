using System.IO.Compression;
using System.Xml;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Odf;

// What guards the saving in place: a document is rather written anew, with less of the file it came from, than not at all or with other words.
sealed partial class OdfMerge
{
    /// <summary>Whether what goes wrong in here is thrown, not only passed over: programs that check this code set it.</summary>
    internal static bool Strict { get; set; }

    /// <summary>The most a spreadsheet's content may be for what was made of it to be read once more.</summary>
    const int Read = 16 << 20;

    /// <summary>What comes of saving in place; null where that fails, so that the document is written anew.</summary>
    static byte[]? Guarded(Func<byte[]?> save)
    {
        try
        {
            return save();
        }
        catch (Exception e) when (!Strict && e is not (OutOfMemoryException or OperationCanceledException))
        {
            return null;
        }
    }

    /// <summary>Holds what the file says now against the document: the words of its texts, in their order.</summary>
    /// <param name="now">The document as it is.</param>
    /// <param name="anew">What it is written as where it is written anew: what that cannot say need not be in the file either.</param>
    /// <param name="counted">Whether the number of its slides stands somewhere: slides have no field for it, and so numbers do not count.</param>
    /// <exception cref="InvalidDataException">The file reads otherwise.</exception>
    static void Compare(byte[] whole, byte[] now, byte[] anew, bool counted)
    {
        List<string> Said(byte[] office) => counted ? [.. Words(office).Select(w => string.Concat(w.Where(c => !char.IsAsciiDigit(c))))] : Words(office);
        List<string> Read(byte[] file)
        {
            using var package = OpcPackage.Open(file);
            return Said(package.Origin!);
        }
        var (said, wanted) = (Read(whole), Said(now));
        if (Apart(said, wanted) is { } apart && Apart(said, Read(anew)) != null)
            throw new InvalidDataException("What was changed cannot be said in the file: " + apart) { Data = { ["file"] = whole } };
    }

    /// <summary>Where two documents part, each with some letters from there on; null where they say the same.</summary>
    static string? Apart(List<string> first, List<string> second)
    {
        for (var i = 0; i < Math.Max(first.Count, second.Count); i++)
        {
            var (one, other) = (i < first.Count ? first[i] : "", i < second.Count ? second[i] : "");
            // What a file has written around the numbers of all its notes, a new one has too.
            if (one == other || one.StartsWith(OfNote) && other.StartsWith(OfNote) && one.EndsWith(other[1..], StringComparison.Ordinal) && one.Length - other.Length <= 20)
                continue;
            var at = Math.Max(0, one.AsSpan().CommonPrefixLength(other) - 8);
            return $"{one.AsSpan(at, Math.Min(40, one.Length - at))} / {other.AsSpan(at, Math.Min(40, other.Length - at))}";
        }
        return null;
    }

    const char OfNote = '\u0001';

    /// <summary>
    /// The letters of a document of Office, without blanks: those of its text or of its slides one after the other, then those of all else that has text and that the document
    /// names. What fields come to does not count: it goes with the pages, the time, the names of the file.
    /// </summary>
    static List<string> Words(byte[] office)
    {
        using var archive = new ZipArchive(new MemoryStream(office, writable: false));
        // What the text names: notes and comments by their numbers, headers and footers by their relationships.
        var named = new List<string>();
        var slides = new List<(int Place, string Words)>();
        var notes = new List<string>();
        var parts = new HashSet<string>(StringComparer.Ordinal);
        if (archive.GetEntry("word/document.xml") is { } text)
        {
            using (var stream = text.Open())
                slides.Add((0, string.Concat(Letters(stream, named).Values.SelectMany(v => v))));
            var there = new Dictionary<string, string>(StringComparer.Ordinal);
            if (archive.GetEntry("word/_rels/document.xml.rels") is { } relations)
            {
                using var stream = relations.Open();
                foreach (var relation in BoundedXml.Load(stream).Root!.Elements())
                    there[(string?)relation.Attribute("Id") ?? ""] = "word/" + (string?)relation.Attribute("Target");
            }
            foreach (var name in named.Distinct(StringComparer.Ordinal))
            {
                if (there.GetValueOrDefault(name) is { } part)
                    parts.Add(part);
            }
            foreach (var kind in new[] { "footnote", "endnote", "comment" })
            {
                if (archive.GetEntry($"word/{kind}s.xml") is not { } part)
                    continue;
                using var stream = part.Open();
                var held = Letters(stream, null);
                foreach (var name in named.Where(n => n.StartsWith(kind, StringComparison.Ordinal)).Distinct(StringComparer.Ordinal))
                    notes.AddRange(held.GetValueOrDefault(name, []).Where(p => p.Length > 0).Select(p => (kind == "comment" ? "" : OfNote) + p));
            }
        }
        var others = new HashSet<string>(StringComparer.Ordinal);
        foreach (var entry in archive.Entries)
        {
            var name = entry.FullName;
            var slide = name.StartsWith("ppt/slides/slide", StringComparison.Ordinal) && name.EndsWith(".xml", StringComparison.Ordinal);
            if (!slide && !parts.Contains(name) && !(name.StartsWith("ppt/notesSlides/", StringComparison.Ordinal) && name.EndsWith(".xml", StringComparison.Ordinal)))
                continue;
            using var stream = entry.Open();
            // The shapes of a slide stand one over the other: which of them comes first is no matter of words.
            var letters = string.Concat(Letters(stream, null).Values.SelectMany(v => v).Order(StringComparer.Ordinal));
            if (letters.Length == 0)
                continue;
            if (slide)
                slides.Add((int.TryParse(name.AsSpan(16, name.Length - 20), out var number) ? number : 0, letters));
            else
                others.Add(letters);
        }
        return [.. slides.OrderBy(m => m.Place).Select(m => m.Words), .. notes, .. others.Order(StringComparer.Ordinal)];
    }

    /// <summary>
    /// The letters of a part by its paragraphs, those of each note or comment ("footnote2") by themselves. What stands there once more for older programs does not count, nor what fields show
    /// that are no text of somebody's.
    /// </summary>
    /// <param name="named">Filled with the notes, comments, headers and footers the part names.</param>
    static Dictionary<string, List<string>> Letters(Stream part, List<string>? named)
    {
        var (all, letters, holder) = (new Dictionary<string, List<string>>(StringComparer.Ordinal), new System.Text.StringBuilder(), "");
        // The fields that are open, each with what it says and whether its result counts.
        var fields = new List<(System.Text.StringBuilder Says, bool Result, bool Counts)>();
        void Line()
        {
            if (!all.TryGetValue(holder, out var lines))
                all[holder] = lines = [];
            if (letters.Length > 0)
                lines.Add(letters.ToString());
            letters.Clear();
        }
        static bool Written(string says) =>
            says.TrimStart() is var said && new[] { "TOC", "INDEX", "TOA", "HYPERLINK", "BIBLIOGRAPHY", "CITATION", "ADDIN", "FORM", "QUOTE" }.Any(k => said.StartsWith(k, StringComparison.OrdinalIgnoreCase));
        using var reader = XmlReader.Create(part, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CheckCharacters = false });
        var within = "";
        while (!reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element)
            {
                var name = reader.LocalName;
                if (name is "Fallback" or "fld" || name == "fldSimple" && !Written(reader.GetAttribute("instr", reader.NamespaceURI) ?? ""))
                {
                    reader.Skip();
                    continue;
                }
                switch (name)
                {
                    case "footnoteReference" or "endnoteReference" or "commentReference":
                        named?.Add(name[..^9] + reader.GetAttribute("id", reader.NamespaceURI));
                        break;
                    case "headerReference" or "footerReference":
                        named?.Add(reader.GetAttribute("id", Ns.R.NamespaceName) ?? "");
                        break;
                    case "footnote" or "endnote" or "comment":
                        Line();
                        holder = name + reader.GetAttribute("id", reader.NamespaceURI);
                        break;
                    case "fldChar":
                        switch (reader.GetAttribute("fldCharType", reader.NamespaceURI))
                        {
                            case "begin":
                                fields.Add((new(), false, true));
                                break;
                            case "separate" when fields.Count > 0:
                                fields[^1] = fields[^1] with { Result = true, Counts = Written(fields[^1].Says.ToString()) };
                                break;
                            case "end" when fields.Count > 0:
                                fields.RemoveAt(fields.Count - 1);
                                break;
                        }
                        break;
                }
                within = reader.IsEmptyElement ? "" : name;
            }
            else if (reader.NodeType == XmlNodeType.EndElement)
            {
                if (reader.LocalName == "p")
                    Line();
                within = "";
            }
            else if (reader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA)
            {
                if (within == "instrText" && fields is [.., { Result: false } open])
                    open.Says.Append(reader.Value);
                else if (within is "t" or "delText" && fields.TrueForAll(f => f.Counts))
                {
                    foreach (var c in reader.Value)
                    {
                        if (!char.IsWhiteSpace(c))
                            letters.Append(c);
                    }
                }
            }
            reader.Read();
        }
        Line();
        return all;
    }

    /// <summary>Holds what the cells of a file come to against those of the workbook (see the other one).</summary>
    static void Compare(Workbook said, Workbook now, Func<Workbook> anew)
    {
        if (Apart(said, now) is not { } apart)
            return;
        using var other = anew();
        if (Apart(said, other) != null)
            throw new InvalidDataException("What was changed cannot be said in the file: " + apart);
    }

    /// <summary>The first cell two workbooks have otherwise; null where they show the same values.</summary>
    static string? Apart(Workbook first, Workbook second)
    {
        if (first.Sheets.Count != second.Sheets.Count)
            return $"{first.Sheets.Count} / {second.Sheets.Count} sheets";
        for (var i = 0; i < first.Sheets.Count; i++)
        {
            if (first.Sheets[i].HasCells != second.Sheets[i].HasCells || !first.Sheets[i].HasCells)
                continue;
            string Told(CellRef cell, CellValue one, CellValue other) => $"{first.Sheets[i].Name}!{cell} {one} / {other}";
            // What a formula nobody has calculated yet comes to is found when the file is opened, and so is what one comes to that the file gives no value of.
            static HashSet<CellRef> Waiting(Worksheet sheet) => sheet.FilledCells().Where(c => c.HasFormula && c.Value.Kind == ValueKind.Empty).Select(c => c.Cell).ToHashSet();
            var (open, unsaid, sheet) = (Waiting(second.Sheets[i]), Waiting(first.Sheets[i]), second.Sheets[i]);
            // The cells an array formula fills are found with its first.
            bool Found(Worksheet of, CellRef cell) =>
                (open.Count > 0 || unsaid.Count > 0) && (of.ArrayRange(cell.Row, cell.Column)?.First ?? cell) is var home && (open.Contains(home) || unsaid.Contains(home));
            using var others = sheet.FilledCells().Where(c => Shows(c.Value) && !Found(sheet, c.Cell)).GetEnumerator();
            foreach (var cell in first.Sheets[i].FilledCells())
            {
                if (!Shows(cell.Value) || Found(first.Sheets[i], cell.Cell))
                    continue;
                if (!others.MoveNext())
                    return Told(cell.Cell, cell.Value, default);
                if (others.Current is var other && (other.Cell != cell.Cell || !Alike(cell.Value, other.Value) && !(Counted(cell.Value) && Counted(other.Value))))
                    return other.Cell == cell.Cell ? Told(cell.Cell, cell.Value, other.Value) : Told(cell.Cell, cell.Value, default) + ", " + Told(other.Cell, default, other.Value);
            }
            if (others.MoveNext())
                return Told(others.Current.Cell, default, others.Current.Value);
        }
        return null;

        // The name a table gives a column that has none in the file: it counts them.
        bool Counted(CellValue value) => value.IsText && value.Text.AsSpan().TrimEnd("0123456789") is var word && word.Length < value.Text.Length
            && (word.SequenceEqual(RangeTables.Word(first)) || word.SequenceEqual(RangeTables.Word(second)));
    }

    static bool Shows(CellValue value) => value.Kind != ValueKind.Empty && !(value.IsText && value.Text.Length == 0);

    static bool Alike(CellValue first, CellValue second) =>
        first.IsNumber && second.IsNumber ? Math.Abs(first.Number - second.Number) <= 1e-9 * Math.Max(1, Math.Abs(first.Number))
        : first.IsText && second.IsText ? string.Concat(first.Text.Where(c => !char.IsWhiteSpace(c))) == string.Concat(second.Text.Where(c => !char.IsWhiteSpace(c)))
        : first.Kind == second.Kind && first.Equals(second);
}
