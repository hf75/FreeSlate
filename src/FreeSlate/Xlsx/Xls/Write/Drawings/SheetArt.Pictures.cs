using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Pictures and links of objects.
    sealed partial class SheetArt
    {
        const int CropTop = 0x100, CropBottom = 0x101, CropLeft = 0x102, CropRight = 0x103, Blip = 0x104, BlipName = 0x105, BlipMarks = 0x106, Transparent = 0x107,
            Contrast = 0x108, Brightness = 0x109, PictureMarks = 0x13F;

        static readonly Guid LinkClass = new("79EAC9D0-BAF9-11CE-8C82-00AA004BA90B"), UrlClass = new("79EAC9E0-BAF9-11CE-8C82-00AA004BA90B"),
            FileClass = new("00000303-0000-0000-C000-000000000046"), UrlData = new("F4815879-1D3B-487F-AF2C-825DC4852763");

        /// <summary>
        /// A picture. What the format has for it is cropping, a color made clear, brightness, contrast, gray and black and
        /// white; where a picture has another outline, soft edges or two tones, Excel paints the picture so and stores that,
        /// which is not done here: the picture itself is stored, and beside it, as with Excel, its markup.
        /// </summary>
        void PictureOf(XElement element, in Stand stand)
        {
            var (own, style) = (Child(element, "spPr"), Child(element, "style"));
            var fill = Child(element, "blipFill");
            var blip = Child(fill, "blip");
            var id = NewShape();
            var properties = new ShapeProperties();
            var flags = Turn(properties, Child(own, "xfrm"));
            var number = RelationshipId(blip, "embed") is { } inside ? owner.Picture(part, inside) : 0;
            var outside = RelationshipId(blip, "link") is { } link && owner.book.Package.Relationship(part, link) is { External: true } relationship ? relationship.Target : null;
            if (number > 0)
                properties.Picture(Blip, number);
            if (outside != null)
                properties.Text(BlipName, outside).Set(BlipMarks, number > 0 ? 0x9 : 0xD);
            var lost = Look(properties, blip);
            var crop = Child(fill, "srcRect");
            foreach (var (name, side) in ((string, int)[])[("t", CropTop), ("b", CropBottom), ("l", CropLeft), ("r", CropRight)])
            {
                if (Number(crop, name) is { } part && part != 0)
                    properties.Set(side, (int)Math.Round(Math.Clamp(part / 100_000, -1000, 1000) * 65_536));
            }
            var looks = Looks(properties);
            looks.Fill(own, style);
            var locks = Child(Child(element.Elements().FirstOrDefault(), "cNvPicPr"), "picLocks");
            looks.Line(own, style, open: true, locked: Flag(locks, "noChangeArrowheads"));
            Gray(properties, own);
            looks.Effects(own, style);
            looks.Solid(own);
            var facts = Facts(element);
            var settings = Child(element.Elements().FirstOrDefault(), "cNvPicPr");
            properties.Marks(ShapeMarks, Flag(settings, "preferRelativeResize", true) ? 0x0010_0010u : 0x0010_0000u);
            lost |= Named(properties, facts, Text(element, "macro"), stand, locks);
            if (outside == null && Text(facts, "descr") is { Length: > 0 } text && FileName(text) is { Length: > 0 } file)
                properties.Text(BlipName, file);
            lost |= Child(own, "custGeom") != null || Text(Child(own, "prstGeom"), "prst") is not (null or "rect");
            if (lost || looks.Lost)
                Keep(properties, element, stand);
            Remember(facts, id);
            Add(id, ShapeForms.Picture, flags | Typed, properties, stand.Spot, Known(8, FlagsOf(element, stand), output =>
            {
                // What kind of picture it is, none that belongs to a program, and that it is no object.
                output.U16(0x07).U16(2).U16(0xFFFF).U16(0x08).U16(2).U16(0);
                Macro(output, Text(element, "macro"));
            }));
        }

        /// <summary>The name of a picture: its description taken as the path of a file, without the folders and the ending.</summary>
        static string FileName(string path)
        {
            var name = path[(path.LastIndexOfAny(['/', '\\', ':']) + 1)..];
            return name.LastIndexOf('.') is >= 0 and var dot ? name[..dot] : name;
        }

        /// <summary>What is done to a picture's colors; whether something of it is only in the markup.</summary>
        static bool Look(ShapeProperties properties, XElement? blip)
        {
            var lost = false;
            var marks = 0x0006_0000u;
            foreach (var change in blip?.Elements() ?? [])
            {
                switch (change.Name.LocalName)
                {
                    case "grayscl":
                        marks |= 4;
                        break;
                    case "biLevel":
                        marks |= 6;
                        break;
                    case "lum":
                    {
                        var (bright, contrast) = ((Number(change, "bright") ?? 0) / 100_000, (Number(change, "contrast") ?? 0) / 100_000);
                        // Contrast counts as a factor: under one below none, above it as far as the rest to all.
                        if (contrast != 0)
                            properties.Set(Contrast, (int)Math.Round(Math.Clamp(contrast < 0 ? 1 + contrast : 1 / Math.Max(1e-4, 1 - contrast), 0, 32_767) * 65_536));
                        if (bright != 0)
                            properties.Set(Brightness, (int)Math.Round(Math.Clamp(bright, -1, 1) / 2 * 65_536));
                        break;
                    }
                    case "clrChange" when Child(change, "clrFrom")?.Elements().FirstOrDefault() is { } color && Text(color, "val") is { Length: 6 } hex
                        && uint.TryParse(hex, System.Globalization.NumberStyles.AllowHexSpecifier, System.Globalization.CultureInfo.InvariantCulture, out var rgb):
                        properties.Set(Transparent, (rgb & 0xFF) << 16 | rgb & 0xFF00 | rgb >> 16);
                        break;
                    case "extLst":
                        lost |= change.Descendants().Any(e => e.Name.LocalName is "svgBlip" or "imgProps");
                        break;
                    default:
                        lost = true;
                        break;
                }
            }
            properties.Marks(PictureMarks, marks);
            return lost;
        }

        // ------------------------------------------------------------------------------------------------------------
        // Links

        /// <summary>Where a click on an object leads ([MS-ODRAW] 2.2.62, [MS-OSHARED] 2.3.7.1); false for a link that leads nowhere.</summary>
        bool Address(ShapeProperties properties, XElement click)
        {
            var relationship = RelationshipId(click) is { Length: > 0 } id ? owner.book.Package.Relationship(part, id) : null;
            if (relationship == null)
                return false;
            var target = relationship.Target;
            string? place = null;
            if (target.IndexOf('#') is >= 0 and var mark)
                (target, place) = (target[..mark], target[(mark + 1)..]);
            // A place of the workbook is written as a link within the package.
            if (!relationship.External)
                target = "";
            if (target.Length == 0 && place is not { Length: > 0 })
                return false;
            var data = new BiffWriter();
            data.Bytes(LinkClass.ToByteArray()).U32(2);
            // An address as a whole begins with its kind; what does not is a file beside the workbook.
            var colon = target.IndexOf(':');
            data.U32((target.Length > 0 ? colon > 1 ? 3u : 1u : 0u) | (place != null ? 8u : 0));
            if (target.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase))
            {
                // Measured: an address of a letter stands where paths of files do.
                data.Bytes(FileClass.ToByteArray()).U16(0).I32(target.Length + 1);
                foreach (var character in target)
                    data.U8(character < 0x100 ? character : '?');
                data.U8(0).U16(0xFFFF).U16(0xDEAD).Zeros(24);
            }
            else if (target.Length > 0)
            {
                target = SheetRecords.Cut(target, 2084);
                data.Bytes(UrlClass.ToByteArray()).I32(2 * (target.Length + 1) + 24).Characters(target, true).U16(0).Bytes(UrlData.ToByteArray()).U32(0).U32(0x0300_ABA5);
            }
            if (place != null)
                data.I32(place.Length + 1).Characters(place, true).U16(0);
            properties.Data(Link, data.ToArray());
            if (Text(click, "tooltip") is { Length: > 0 } tip)
                properties.Text(Tip, tip);
            return true;
        }
    }
}
