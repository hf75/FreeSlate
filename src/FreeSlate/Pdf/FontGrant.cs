using FreeSlate.Text;

namespace FreeSlate.Pdf;

// The embedded outline may be used for viewing and printing even when
// the program provides no affirmative permission to compose new text.
// fsType is an indication from the font, not a way to verify a licence.
readonly record struct FontGrant(int Usage,bool NoSubset,bool BitmapOnly)
{
    internal bool Editable => Usage is 0 or 8 && !BitmapOnly;
    internal bool MaySubset => Editable && !NoSubset;

    internal static FontGrant? Read(ReadOnlySpan<byte> table)
    {
        if (table.Length<10) return null;
        int version=PdfSfnt.U16(table,0), flags=PdfSfnt.U16(table,8);
        if (table.Length<(version switch { 0=>68,1=>86,2 or 3 or 4=>96,5=>100,_=>int.MaxValue }))
            return null;
        // Versions 0 and 1 ignore the high bits. Through version 2 a
        // combination denotes the least restrictive indicated usage.
        int usage=flags&15;
        if (version<=2)
            usage=(usage&8)!=0 ? 8 : (usage&4)!=0 ? 4 : (usage&2)!=0 ? 2 : usage;
        return new(usage,version>=2 && (flags&256)!=0,version>=2 && (flags&512)!=0);
    }
}

sealed partial class PdfFont
{
    internal bool HasProgram { get; private set; }
    internal bool CanCompose { get; private set; } = true;
    readonly Dictionary<FontData,bool> outlinePermissions = [];
    FontData? bundled;

    // FontData.Table copies the requested table. Cache by face, including
    // per-character substitutes, and only inspect faces used for new text.
    bool MayCopyOutline(FontData drawing)
    {
        if (!outlinePermissions.TryGetValue(drawing,out bool allowed))
            outlinePermissions[drawing]=allowed=FontGrant.Read(drawing.Table("OS/2")) is { MaySubset:true };
        return allowed;
    }

    Letter SubstituteForEdit(string text)
    {
        if (bundled==null)
        {
            using var source=typeof(PdfDocument).Assembly.GetManifestResourceStream("PdfRoboto.ttf")
                ?? throw new InvalidDataException("Missing PDF fallback font.");
            byte[] data=new byte[checked((int)source.Length)];
            source.ReadExactly(data);
            bundled=new FontData(data,"Roboto-Regular.ttf","Roboto");
        }
        uint id=bundled.GlyphFor(char.ConvertToUtf32(text,0));
        if (id==0) throw new InvalidDataException("No editable font for this form character.");
        double units=bundled.UnitsPerEm;
        return new(text,id,bundled.Outline(id),units,bundled.GlyphAdvance(id)/units,
            text==" ",null,0,0,0);
    }
}

sealed partial class Interpreter
{
    // Keep an existing page or unedited field appearance unchanged.
    // Authoring a new value needs a usable local face or an explicit
    // editing grant. The fallback's outlines go into a separate Type 3.
    PdfFont ValueFont(Dict definition,bool editing)
    {
        var font=Font(definition);
        if (!editing || font.CanCompose) return font;
        var traits=font.Characteristics;
        return LabelFont(!traits.Proportional ? "Courier" : traits.Serifed ? "Times" : "Helvetica",
            traits.FontWeight>=600,traits.Italic);
    }
}
