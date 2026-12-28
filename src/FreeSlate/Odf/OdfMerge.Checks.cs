using System.IO.Compression;
using System.Xml;
using FreeSlate.Opc;
using FreeSlate.Xlsx;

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
    /// <exception cref="InvalidDataException">The file reads otherwise.</exception>
    static void Compare(byte[] whole, byte[] now, byte[] anew)
    {
        static List<string> Read(byte[] file)
        {
            using var package = OpcPackage.Open(file);
            return Words(package.Origin!);
        }
        var (said, wanted) = (Read(whole), Words(now));
        if (Apart(said, wanted) is { } apart && Apart(said, Read(anew)) != null)
            throw new InvalidDataException("What was changed cannot be said in the file: " + apart) { Data = { ["file"] = whole } };
    }

    /// <summary>Where two documents part, each with some letters from there on; null where they say the same.</summary>
    static string? Apart(List<string> first, List<string> second)
    {
        for (var i = 0; i < Math.Max(first.Count, second.Count); i++)
        {
            var (one, other) = (i < first.Count ? first[i] : "", i < second.Count ? second[i] : "");
            if (one == other)
                continue;
            var at = Math.Max(0, one.AsSpan().CommonPrefixLength(other) - 8);
            return $"{one.AsSpan(at, Math.Min(40, one.Length - at))} / {other.AsSpan(at, Math.Min(40, other.Length - at))}";
        }
        return null;
    }

    /// <summary>The letters of a document of Office, without blanks: those of its text or of its slides one after the other, then those of all else that has text.</summary>
    static List<string> Words(byte[] office)
    {
        var (main, others) = (new List<(int Place, string Words)>(), new List<string>());
        using var archive = new ZipArchive(new MemoryStream(office, writable: false));
        foreach (var entry in archive.Entries)
        {
            var name = entry.FullName;
            if (!name.EndsWith(".xml", StringComparison.Ordinal) || name.Contains("_rels", StringComparison.Ordinal))
                continue;
            var last = name[(name.LastIndexOf('/') + 1)..^4];
            var kind = last.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
            var text = name.StartsWith("word/", StringComparison.Ordinal) && kind is "document" or "header" or "footer" or "footnotes" or "endnotes" or "comments";
            if (!text && !name.StartsWith("ppt/slides/", StringComparison.Ordinal) && !name.StartsWith("ppt/notesSlides/", StringComparison.Ordinal))
                continue;
            using var stream = entry.Open();
            // The shapes of a slide stand one over the other: which of them comes first is no matter of words.
            var letters = string.Concat(text ? Letters(stream) : Letters(stream).Order(StringComparer.Ordinal));
            if (letters.Length == 0)
                continue;
            if (kind is "document" or "slide")
                main.Add((int.TryParse(last[kind.Length..], out var number) ? number : 0, letters));
            else
                others.Add(letters);
        }
        others.Sort(StringComparer.Ordinal);
        return [.. main.OrderBy(m => m.Place).Select(m => m.Words), .. others];
    }

    /// <summary>The letters of a part by its paragraphs. What stands there once more for older programs does not count.</summary>
    static List<string> Letters(Stream part)
    {
        var (all, letters) = (new List<string>(), new System.Text.StringBuilder());
        using var reader = XmlReader.Create(part, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CheckCharacters = false });
        var within = false;
        while (!reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "Fallback")
            {
                reader.Skip();
                continue;
            }
            if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "p" && letters.Length > 0)
            {
                all.Add(letters.ToString());
                letters.Clear();
            }
            if (reader.NodeType is XmlNodeType.Element or XmlNodeType.EndElement)
                within = reader.NodeType == XmlNodeType.Element && !reader.IsEmptyElement && reader.LocalName is "t" or "delText";
            else if (within && reader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA)
            {
                foreach (var c in reader.Value)
                {
                    if (!char.IsWhiteSpace(c))
                        letters.Append(c);
                }
            }
            reader.Read();
        }
        all.Add(letters.ToString());
        return all;
    }

    /// <summary>Holds what the cells of a file come to against those of the workbook (see the other one).</summary>
    static void Compare(Workbook said, Workbook now, Func<Workbook> anew)
    {
        if (Alike(said, now))
            return;
        using var other = anew();
        if (!Alike(said, other))
            throw new InvalidDataException("What was changed cannot be said in the file.");
    }

    static bool Alike(Workbook first, Workbook second)
    {
        if (first.Sheets.Count != second.Sheets.Count)
            return false;
        for (var i = 0; i < first.Sheets.Count; i++)
        {
            if (first.Sheets[i].HasCells != second.Sheets[i].HasCells || !first.Sheets[i].HasCells)
                continue;
            using var others = second.Sheets[i].FilledCells().Where(c => Shows(c.Value)).GetEnumerator();
            foreach (var cell in first.Sheets[i].FilledCells())
            {
                if (Shows(cell.Value) && !(others.MoveNext() && others.Current is var other && other.Cell == cell.Cell && Alike(cell.Value, other.Value)))
                    return false;
            }
            if (others.MoveNext())
                return false;
        }
        return true;
    }

    static bool Shows(CellValue value) => value.Kind != ValueKind.Empty && !(value.IsText && value.Text.Length == 0);

    static bool Alike(CellValue first, CellValue second) =>
        first.IsNumber && second.IsNumber ? Math.Abs(first.Number - second.Number) <= 1e-9 * Math.Max(1, Math.Abs(first.Number))
        : first.IsText && second.IsText ? string.Concat(first.Text.Where(c => !char.IsWhiteSpace(c))) == string.Concat(second.Text.Where(c => !char.IsWhiteSpace(c)))
        : first.Kind == second.Kind && first.Equals(second);
}
