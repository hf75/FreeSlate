using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    /// <summary>The pictures of headers and footers, which have a store of their own.</summary>
    ArtGroup headerPictures => sharedHeaderPictures ??= ArtGroup.Read(book.HeaderPictures);
    ArtGroup? sharedHeaderPictures;

    sealed partial class XlsxSheet
    {
        /// <summary>
        /// The pictures of the sheet's header and footer ([MS-XLS] 2.4.138): shapes named for where they stand ("LH" is the
        /// left of the header, "RF" the right of the footer), so large as their anchors tell in pixels.
        /// </summary>
        /// <returns>The relationship of their drawing in the older markup, or null where there are none.</returns>
        string? HeaderDrawing()
        {
            if (sheet.HeaderPictures == null)
                return null;
            var relationships = new Relationships();
            var shapes = new ShapeMarkup(owner, index, "xdr", relationships.Add) { Store = owner.headerPictures };
            var markup = new StringBuilder();
            var numbers = new SortedSet<int>();
            var order = 0;
            foreach (var shape in sheet.HeaderPictures.Shapes())
            {
                order++;
                if (shape.Child is not { } box || shapes.Shown(shape) is not { } picture || shape.Properties.Text(0x380) is not { } place || !Places.Contains(place))
                    continue;
                numbers.Add(shape.Id >> 10);
                static string Points(int pixels) => (Math.Max(pixels, 0) * 0.75).ToString("0.##", CultureInfo.InvariantCulture) + "pt";
                markup.Append("<v:shape id=\"").Append(place).Append("\" o:spid=\"_x0000_s").Append(shape.Id).Append("\" type=\"#_x0000_t75\" style=\"position:absolute;margin-left:0;margin-top:0;width:")
                    .Append(Points(box.Right)).Append(";height:").Append(Points(box.Bottom)).Append(";z-index:").Append(order).Append("\"><v:imagedata o:relid=\"").Append(picture)
                    .Append("\" o:title=\"").Append(XmlOut.Escape(shapes.PictureName(shape), attribute: true)).Append('"').Append(shapes.OldPicture(shape)).Append("/><o:lock v:ext=\"edit\" rotation=\"t\"/></v:shape>");
            }
            if (markup.Length == 0)
                return null;
            var head = new StringBuilder("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">")
                .Append("<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"").AppendJoin(',', numbers).Append("\"/></o:shapelayout>");
            OldForms(head, [75]);
            return OldPart(head.Append(markup).Append("</xml>").ToString(), relationships);
        }

        /// <summary>Left, center, right of the header and the footer; those of the first page and of even ones have an ending.</summary>
        static readonly HashSet<string> Places = [.. from side in (string[])["L", "C", "R"] from half in (string[])["H", "F"] from page in (string[])["", "EVEN", "FIRST"] select side + half + page];

        /// <summary>The picture behind the cells of the sheet, a bitmap ([MS-XLS] 2.4.19).</summary>
        /// <returns>Its relationship, or null where there is none.</returns>
        string? Background()
        {
            if (sheet.Background is not { Length: > 8 } data || data[0] != 9 || ArtGroup.Bitmap(data[8..]) is not { } bitmap)
                return null;
            return Relationship(OfficeRelationships + "/image", owner.Media(new ArtPicture(bitmap, "bmp")));
        }
    }

    sealed partial class ShapeMarkup
    {
        /// <summary>The store the numbers of pictures lead into.</summary>
        public ArtGroup Store { get => store ??= owner.pictures; init => store = value; }
        ArtGroup? store;

        /// <summary>The relationship of the picture a shape shows, or null where it shows none.</summary>
        public string? Shown(ArtShape shape) => Blip(shape.Properties, 0x104) is { } picture ? Embed(picture) : null;

        public string PictureName(ArtShape shape) => Clean(shape.Properties.Text(0x105) ?? "");

        /// <summary>How much of a picture is cut off, and how bright and rich in contrast it is, as the older markup says it.</summary>
        public string OldPicture(ArtShape shape)
        {
            var p = shape.Properties;
            var markup = new StringBuilder();
            foreach (var (name, id) in (ReadOnlySpan<(string, int)>)[("cropleft", 0x102), ("croptop", 0x100), ("cropright", 0x103), ("cropbottom", 0x101)])
            {
                if (p[id] is { } part && part != 0)
                    markup.Append(' ').Append(name).Append("=\"").Append(part).Append("f\"");
            }
            if (p[0x108] is { } gain && gain != 65536)
                markup.Append(" gain=\"").Append(gain).Append("f\"");
            if (p[0x109] is { } black && black != 0)
                markup.Append(" blacklevel=\"").Append(black).Append("f\"");
            if (p.Switch(0x13F, 2) == true)
                markup.Append(" grayscale=\"t\"");
            if (p.Switch(0x13F, 1) == true)
                markup.Append(" bilevel=\"t\"");
            return markup.ToString();
        }
    }
}
