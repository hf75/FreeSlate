using System.Globalization;
using FreeSlate.Drawing;
using FreeSlate.Metafiles;
using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The icon that stands for an embedded file: a sheet of paper with a corner turned down, the file's extension on a band in
/// a color for its kind, and its name below. Excel shows the icon of the program Windows opens the file with; what those
/// are only Windows knows, and this one is drawn here. Its measures are Excel's (measured): 32 pixels high at the top, the
/// name in letters of 12 pixels below it, 12 pixels left at each side of the name.
/// </summary>
static class EmbeddedIcon
{
    const double Pt = PictureText.Point;

    /// <summary>The widest line of a name; a longer one goes on in the next, up to three.</summary>
    const int Widest = 160, Most = 3;

    static RgbColor Rgb(uint rgb) => new((rgb >> 16 & 0xFF) / 255.0, (rgb >> 8 & 0xFF) / 255.0, (rgb & 0xFF) / 255.0);

    /// <summary>The colors of the bands: tables, texts, slides, pages, pictures, archives, all others.</summary>
    static uint Band(string extension) => extension switch
    {
        "xlsx" or "xlsm" or "xlsb" or "xls" or "ods" or "csv" or "tsv" => 0x2E7D4F,
        "docx" or "docm" or "doc" or "odt" or "rtf" or "txt" or "md" => 0x2F5FA8,
        "pptx" or "pptm" or "ppt" or "ppsx" or "odp" => 0xC2562B,
        "pdf" or "xps" => 0xB3352F,
        "png" or "jpg" or "jpeg" or "gif" or "bmp" or "tif" or "tiff" or "svg" or "emf" or "wmf" => 0x7A4FA3,
        "zip" or "7z" or "gz" or "tar" or "rar" => 0x8A6D1F,
        _ => 0x5F6B7A,
    };

    /// <summary>The icon of a file as an enhanced metafile, and its size in points.</summary>
    public static (byte[] Image, double Width, double Height) Draw(string fileName, Workbook book)
    {
        var lines = Broken(fileName, book);
        var width = Math.Max(48, lines.Max(l => (int)Math.Ceiling(l.Width)) + 24);
        var height = 38 + 16 * lines.Count;
        var items = new List<SceneItem>();
        var left = Math.Floor((width - 24) / 2.0);

        string At(double x, double y) => string.Create(CultureInfo.InvariantCulture, $"{(left + x) * Pt:0.###} {(1 + y) * Pt:0.###}");
        // The sheet, its corner, and lines of writing.
        items.Add(new PathsItem([new PathItem($"M{At(0.5, 0.5)}L{At(16.5, 0.5)}L{At(23.5, 7.5)}L{At(23.5, 30.5)}L{At(0.5, 30.5)}Z", Rgb(0xFFFFFF), Rgb(0x7F8790), Pt),
            new PathItem($"M{At(16.5, 0.5)}L{At(16.5, 7.5)}L{At(23.5, 7.5)}Z", Rgb(0xE3E7EC), Rgb(0x7F8790), Pt)]));
        foreach (var (y, long_) in new[] { (5, false), (8, false), (11, true), (14, true) })
            items.Add(new RectItem((left + 4) * Pt, (1 + y) * Pt, (long_ ? 16 : 10) * Pt, Pt, Rgb(0xB9C0C8)));
        var extension = fileName.LastIndexOf('.') is > 0 and var dot ? fileName[(dot + 1)..].ToLowerInvariant() : "";
        items.Add(new RectItem((left - 3) * Pt, 18 * Pt, 30 * Pt, 10 * Pt, Rgb(Band(extension))));
        if (extension.Length is > 0 and <= 5)
        {
            var small = new PictureText(book, "Segoe UI", 8, bold: true);
            var word = extension.ToUpperInvariant();
            var scale = Math.Min(1, 27 / small.Width(word));
            items.Add(small.Line(word, left + 12 - small.Width(word) * scale / 2, 26 - (1 - scale) * 4, Rgb(0xFFFFFF), scale));
        }
        var letters = new PictureText(book, "Segoe UI", 12);
        for (var i = 0; i < lines.Count; i++)
            items.Add(letters.Line(lines[i].Text, Math.Floor((width - lines[i].Width) / 2), 46 + 16 * i, RgbColor.Black));
        return (MetafileWriter.Write(items, width * Pt, height * Pt), width * Pt, height * Pt);
    }

    /// <summary>The name in lines, broken at blanks and where a line is full; the end of one that is too long is left out.</summary>
    static List<(string Text, double Width)> Broken(string name, Workbook book)
    {
        var widths = new PictureText(book, "Segoe UI", 12);
        var lines = new List<(string, double)>();
        var rest = name;
        while (rest.Length > 0 && lines.Count < Most)
        {
            var fits = rest.Length;
            while (fits > 1 && widths.Width(rest[..fits]) > Widest)
                fits--;
            if (fits < rest.Length)
            {
                if (rest.LastIndexOf(' ', fits) is > 0 and var blank)
                    fits = blank;
                else if (char.IsHighSurrogate(rest[fits - 1]) && fits > 1)
                    fits--;
            }
            var line = rest[..fits].Trim();
            rest = rest[fits..].TrimStart();
            if (rest.Length > 0 && lines.Count == Most - 1)
                line = line[..Math.Max(1, line.Length - 2)] + "\u2026";
            lines.Add((line, widths.Width(line)));
        }
        return lines;
    }
}
