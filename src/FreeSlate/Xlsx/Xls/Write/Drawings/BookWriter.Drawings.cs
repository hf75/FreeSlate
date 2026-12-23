using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

// What the drawings of all sheets share.
sealed partial class BookWriter
{
    /// <summary>What the drawings of the sheets share, and what the pictures of their headers and footers do.</summary>
    readonly DrawingStore art = new(), headerArt = new();

    ColorContext? colors;

    /// <summary>The colors of the workbook's theme by the names shapes use.</summary>
    ColorContext Colors
    {
        get
        {
            if (colors != null)
                return colors;
            var part = Related(book.Part, "theme");
            var theme = part != null && Markup(part) is { } root ? FreeSlate.Drawing.Theme.Load(new XDocument(root), part) : FreeSlate.Drawing.Theme.ExcelDefault();
            var names = new Dictionary<string, string>(StringComparer.Ordinal) { ["bg1"] = "lt1", ["tx1"] = "dk1", ["bg2"] = "lt2", ["tx2"] = "dk2" };
            foreach (var name in (string[])["accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"])
                names[name] = name;
            return colors = new ColorContext(theme, names);
        }
    }

    /// <summary>The root of a part in the usual namespaces, of a strict package as well; null for one that cannot be read.</summary>
    XElement? Markup(string part)
    {
        var root = Root(part);
        if (root != null && Strict.IsStrict(root))
            Strict.Transition(root);
        return root;
    }

    /// <summary>The number of a picture by the name a part's relationship has for it; 0 for none.</summary>
    int Picture(string part, string id) =>
        book.Package.Relationship(part, id) is { External: false } relationship && Exists(relationship.Target) ? art.Pictures.Add(Bytes(relationship.Target)) : 0;

    partial void DrawingGroup()
    {
        if (!headerArt.IsEmpty)
            HeaderPicture(output, group: true, headerArt.ToArray(new ShapeProperties().Picture(0x186, 0).Picture(0x1C5, 0), [0x0000_FFFF, 0x00FF_0000, 0x0080_8080, 0x1000_00F7]));
        // Colors of the palette's window.
        if (!art.IsEmpty)
            output.Begin(Rt.MsoDrawingGroup).Bytes(art.ToArray(new ShapeProperties().Marks(0xBF, 0x0008_0008).Set(0x181, 0x0800_0041).Set(0x1C0, 0x0800_0040),
                [0x0800_000D, 0x0800_000C, 0x0800_0017, 0x1000_00F7])).End();
    }

    /// <summary>
    /// A drawing of the pictures in headers and footers, or what these drawings share ([MS-XLS] 2.4.138 HFPicture): in as
    /// many records as it takes, all but the first marked as going on.
    /// </summary>
    static void HeaderPicture(BiffWriter output, bool group, ReadOnlySpan<byte> bytes)
    {
        const int Head = 14, Goes = 4;
        for (var at = 0; at < bytes.Length; at += BiffWriter.Largest - Head)
        {
            output.Begin(Rt.HfPicture).U16(Rt.HfPicture).Zeros(10).U8((group ? 2 : 1) | (at > 0 ? Goes : 0)).U8(0);
            output.Bytes(bytes[at..Math.Min(bytes.Length, at + BiffWriter.Largest - Head)]).End();
        }
    }
}
