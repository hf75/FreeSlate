using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

// What the drawings of all sheets share.
sealed partial class BookWriter
{
    /// <summary>The pictures of the drawings, each once.</summary>
    readonly PictureStore pictures = new();

    /// <summary>For each 1,024 numbers of shapes the drawing that uses them and how many of them it does.</summary>
    readonly List<(int Drawing, int Used)> clusters = [];

    /// <summary>How many drawings there are, and how many shapes in them.</summary>
    int drawings, shapes;

    ColorContext? colors;

    /// <summary>The colors of the workbook's theme by the names shapes use.</summary>
    ColorContext Colors
    {
        get
        {
            if (colors != null)
                return colors;
            var part = Related(book.Part, "theme");
            var theme = part != null && Markup(part) is { } root ? FreeSlate.Drawing.Theme.Load(new XDocument(root), part) : FreeSlate.Drawing.Theme.WordDefault();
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
        book.Package.Relationship(part, id) is { External: false } relationship && Exists(relationship.Target) ? pictures.Add(Bytes(relationship.Target)) : 0;

    partial void DrawingGroup()
    {
        const ushort Group = 0xF000, Facts = 0xF006, MenuColors = 0xF11E;
        if (drawings == 0 && pictures.Count == 0)
            return;
        var art = new BiffWriter();
        art.U16(0xF).U16(Group).I32(0);
        // The numbers of shapes that are given out.
        var most = clusters.Count == 0 ? 1024 : clusters.Count * 1024 + clusters[^1].Used;
        art.U16(0).U16(Facts).I32(16 + clusters.Count * 8).I32(most).I32(clusters.Count + 1).I32(shapes).I32(drawings);
        foreach (var (drawing, used) in clusters)
            art.I32(drawing).I32(used);
        pictures.Write(art);
        // What a shape has that says nothing of it: colors of the palette's window.
        new ShapeProperties().Marks(0xBF, 0x0008_0008).Set(0x181, 0x0800_0041).Set(0x1C0, 0x0800_0040).Write(art);
        art.U16(4 << 4).U16(MenuColors).I32(16).I32(0x0800_000D).I32(0x0800_000C).I32(0x0800_0017).I32(0x1000_00F7);
        art.PutI32(4, art.Length - 8);
        output.Begin(Rt.MsoDrawingGroup).Bytes(art.Written).End();
    }
}
