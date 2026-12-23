using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

// The palette of numbered colors, of which a workbook may have its own.
public sealed partial class Stylesheet
{
    /// <summary>Whether the palette is another than the part's: saving writes it.</summary>
    bool repainted;

    /// <summary>Puts a color in the place of one of the palette, for all cells, shapes and charts that name it by its number.</summary>
    /// <param name="index">The number, 8 to 63; the eight before them are fixed.</param>
    /// <param name="color">The color as red, green and blue (0xRRGGBB).</param>
    public void SetIndexedColor(int index, uint color)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 8);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(index, 63);
        color &= 0xFFFFFF;
        if (indexed[index] != color)
            Repaint([.. indexed[..index], color, .. indexed[(index + 1)..]]);
    }

    /// <summary>Gives the workbook Excel's own palette back (<see cref="Palette.Default"/>).</summary>
    public void ResetIndexedColors()
    {
        uint[] own = [.. Palette.Default, .. indexed[Palette.Default.Count..]];
        if (!indexed.AsSpan().SequenceEqual(own))
            Repaint(own);
    }

    void Repaint(uint[] colors)
    {
        Begin();
        Journal?.Add(new PaletteChange(this, indexed));
        (indexed, repainted) = (colors, true);
    }

    sealed class PaletteChange(Stylesheet styles, uint[] colors) : Cells.Change
    {
        uint[] kept = colors;

        public override void Exchange()
        {
            (kept, styles.indexed) = (styles.indexed, kept);
            styles.repainted = true;
            styles.Version++;
        }
    }

    /// <summary>The part with the palette as it is now: none where it is Excel's own.</summary>
    byte[] Repainted(byte[] part)
    {
        using var stream = new MemoryStream(part, false);
        var document = XDocument.Load(stream);
        var root = document.Root!;
        var main = root.Name.Namespace;
        var colors = root.Element(main + "colors");
        colors?.Element(main + "indexedColors")?.Remove();
        if (!indexed.AsSpan(0, 64).SequenceEqual(Palette.Default.ToArray()))
        {
            if (colors == null)
            {
                colors = new XElement(main + "colors");
                // The schema's place: before the extensions, behind all else.
                if (root.Element(main + "extLst") is { } last)
                    last.AddBeforeSelf(colors);
                else
                    root.Add(colors);
            }
            colors.AddFirst(new XElement(main + "indexedColors", indexed.Select(c => new XElement(main + "rgbColor", new XAttribute("rgb", (0xFF000000 | c).ToString("X8", CultureInfo.InvariantCulture))))));
        }
        else if (colors is { HasElements: false })
            colors.Remove();
        return PackageParts.Bytes(document);
    }
}
