using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    /// <summary>
    /// The shapes of one drawing as DrawingML has them. The rules are those measured with small files of every property
    /// that Excel 16 opened and saved as .xlsx; each stands beside the code it made.
    /// </summary>
    sealed partial class ShapeMarkup
    {
        const string DrawingMain = "http://schemas.openxmlformats.org/drawingml/2006/main";
        const string HiddenFill = "{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}", HiddenLine = "{91240B29-F687-4F45-9708-019B960494DF}",
            HiddenEffects = "{AF507438-7753-43E0-B8FC-AC1667EBCBE1}", ShadowObscured = "{53640926-AAD7-44D8-BBD7-CCE9431645EC}";

        /// <summary>White paper and black ink, as shapes without a color of their own have them.</summary>
        const int Paper = 0xFFFFFF, Ink = 0;

        static string Whole(double value) =>
            ((long)Math.Round(Math.Clamp(value, long.MinValue / 2, long.MaxValue / 2), MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture);

        // ------------------------------------------------------------------------------------------------------------
        // Colors

        /// <summary>
        /// The colors Windows gives its windows, in the order Office Art numbers them; Excel writes out those of the machine
        /// it runs on (measured: 3 is the color of what is selected). These are Windows' own.
        /// </summary>
        static readonly uint[] windows =
        [
            0xF0F0F0, 0x000000, 0xF0F0F0, 0x0078D4, 0xFFFFFF, 0x000000, 0x99B4D1, 0xFFFFFF, 0xA0A0A0, 0x000000,
            0x6D6D6D, 0xBFCDDB, 0x000000, 0xFFFFE1, 0x000000, 0x000000, 0xC8C8C8, 0xFFFFFF, 0x646464, 0xE3E3E3,
        ];

        /// <summary>A color of the workbook's palette, the ones around it included: 64 is a window's text, 65 its ground, 80 and 81 those of a tip.</summary>
        uint PaletteColor(int index) => index switch
        {
            64 or 77 or 79 or 81 => 0x000000,
            65 or 78 => 0xFFFFFF,
            80 => 0xFFFFE1,
            >= 8 and < 64 when owner.book.Palette is { } palette && index - 8 < palette.Length => palette[index - 8],
            >= 0 and < 64 => Palette.Default[index],
            _ => 0x000000,
        };

        /// <summary>
        /// A color ([MS-ODRAW] 2.2.2) in full, with its number in the palette where it is one of it (-1), and with how it is
        /// made of another: darker or lighter by a part of 255.
        /// </summary>
        (uint Color, int Index, char Change, int Amount) Color(ArtProperties shape, int value, int depth = 0)
        {
            var kind = value >> 24 & 0xFF;
            uint own = (uint)((value & 0xFF) << 16 | value & 0xFF00 | value >> 16 & 0xFF);
            if ((kind & 0x08) != 0)
                return (PaletteColor(value & 0xFF), value & 0xFF, ' ', 0);
            if ((kind & 0x10) == 0)
                return ((kind & 0x01) != 0 ? PaletteColor(value & 0xFF) : own, -1, ' ', 0);
            var low = value & 0xFF;
            var (color, index) = (0u, -1);
            if (low < 0xF0)
                color = low < windows.Length ? windows[low] : 0;
            else if (depth == 0)
            {
                var other = low switch
                {
                    0xF1 when shape.Switch(0x1FF, 3) != false => shape[0x1C0] ?? Ink,
                    0xF2 => shape[0x1C0] ?? Ink,
                    0xF3 => shape[0x201] ?? 0x808080,
                    0xF5 => shape[0x183] ?? Paper,
                    0xF6 => shape[0x1C2] ?? Paper,
                    0xF7 when shape.Switch(0x1BF, 4) == false => shape[0x1C0] ?? Ink,
                    _ => shape[0x181] ?? Paper,
                };
                (color, index, _, _) = Color(shape, other, 1);
            }
            var amount = value >> 16 & 0xFF;
            return (value >> 8 & 0x0F) switch { 1 => (color, index, 'd', amount), 2 => (color, index, 'l', amount), _ => (color, index, ' ', 0) };
        }

        /// <summary>
        /// The markup of a color. One of the palette keeps its number in an attribute (measured: also where it is made darker
        /// or lighter, and then the value is the finished color: 0000FF at 118 of 255 is 000076).
        /// </summary>
        string ColorMarkup(ArtProperties shape, int value, int opacity = 65536)
        {
            var (color, index, change, amount) = Color(shape, value);
            var inside = "";
            if (change != ' ')
            {
                if (index >= 0)
                {
                    uint Part(int shift)
                    {
                        var part = (int)(color >> shift & 0xFF);
                        return (uint)(change == 'd' ? part * amount / 255 : 255 - (255 - part) * amount / 255) << shift;
                    }
                    color = Part(16) | Part(8) | Part(0);
                }
                inside = "<a:gamma/><a:" + (change == 'd' ? "shade" : "tint") + " val=\"" + Whole(amount * 100000 / 255.0) + "\"/><a:invGamma/>";
            }
            if (opacity is >= 0 and < 65536)
                inside += "<a:alpha val=\"" + Whole(opacity * 100000.0 / 65536) + "\"/>";
            return "<a:srgbClr val=\"" + color.ToString("X6", CultureInfo.InvariantCulture)
                   + (index >= 0 ? "\" mc:Ignorable=\"a14\" a14:legacySpreadsheetColorIndex=\"" + index.ToString(CultureInfo.InvariantCulture) : "")
                   + (inside.Length > 0 ? "\">" + inside + "</a:srgbClr>" : "\"/>");
        }

        string Solid(ArtProperties shape, int value, int opacity = 65536) => "<a:solidFill>" + ColorMarkup(shape, value, opacity) + "</a:solidFill>";

        static string Extension(string uri, string markup) => "<a:ext uri=\"" + uri + "\">" + markup + "</a:ext>";

        // ------------------------------------------------------------------------------------------------------------
        // Fills

        /// <summary>The fill of a shape that has one.</summary>
        public string Fill(ArtProperties p)
        {
            int color = p[0x181] ?? Paper, back = p[0x183] ?? Paper;
            int opacity = p[0x182] ?? 65536, backOpacity = p[0x184] ?? 65536;
            // Whether the fill turns with the shape.
            var turns = p.Switch(0x1BF, 5) == true ? "1" : "0";
            if (p.FillPattern != null)
                return Patterned(p, p.FillPattern, color, back);
            switch (p[0x180] ?? 0)
            {
                case 1:
                {
                    var picture = Blip(p, 0x186);
                    if (picture != null && Pattern(picture.Bytes) is { } pattern)
                        return Patterned(p, pattern, color, back);
                    return Picture(picture, true, 65536);
                }
                case 2:
                    return Picture(Blip(p, 0x186), true, opacity);
                case 3:
                    return Picture(Blip(p, 0x186), false, opacity);
                case >= 4 and <= 8 and var kind:
                    return Shade(kind);
                case 9:
                    return "<a:noFill/>";
                default:
                    // A fill made of itself has nothing to be made of (measured).
                    return (color >> 24 & 0x10) != 0 && (color & 0xFF) == 0xF0 ? "<a:solidFill><a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/></a:solidFill>" : Solid(p, color, opacity);
            }

            string Picture(ArtPicture? picture, bool tiled, int opacity) =>
                "<a:blipFill dpi=\"0\" rotWithShape=\"" + turns + "\"><a:blip" + (picture == null ? "" : " r:embed=\"" + Embed(picture) + "\"")
                + (opacity < 65536 ? "><a:alphaModFix amt=\"" + Whole(opacity * 100000.0 / 65536) + "\"/></a:blip>" : "/>") + "<a:srcRect/>"
                + (tiled ? "<a:tile tx=\"0\" ty=\"0\" sx=\"100000\" sy=\"100000\" flip=\"none\" algn=\"tl\"/>" : "<a:stretch><a:fillRect/></a:stretch>") + "</a:blipFill>";

            // A shade from the fill's color, or along a list of colors, to the back color. The focus says where it ends: 100 %
            // at the far side, 50 % in the middle, from where it goes back; below zero the shade runs the other way.
            string Shade(int kind)
            {
                var stops = new List<(double At, string Color)>();
                if (p.Data(0x197) is { Length: >= 6 } list)
                {
                    int count = BinaryPrimitives.ReadUInt16LittleEndian(list), size = BinaryPrimitives.ReadUInt16LittleEndian(list.AsSpan(4));
                    for (var i = 0; size == 8 && i < count && 14 + i * 8 <= list.Length; i++)
                    {
                        var at = BinaryPrimitives.ReadInt32LittleEndian(list.AsSpan(10 + i * 8)) / 65536.0;
                        stops.Add((Math.Clamp(at, 0, 1), ColorMarkup(p, BinaryPrimitives.ReadInt32LittleEndian(list.AsSpan(6 + i * 8)))));
                    }
                }
                if (stops.Count < 2)
                    stops = [(0, ColorMarkup(p, color, opacity)), (1, ColorMarkup(p, back, backOpacity))];
                double angle = (p[0x18B] ?? 0) / 65536.0, focus = Math.Clamp((p[0x18C] ?? 0) / 100.0, -1, 1);
                if (angle < 0)
                    (angle, focus) = (angle + 180, -focus);
                var all = new List<(double At, string Color)>();
                void Along(double from, double to, bool reversed)
                {
                    if (to - from < 1e-9)
                        return;
                    var part = reversed ? stops.Select(s => (At: 1 - s.At, s.Color)).Reverse() : stops;
                    foreach (var (at, stop) in part)
                    {
                        var place = from + at * (to - from);
                        if (all.Count == 0 || all[^1] != (place, stop))
                            all.Add((place, stop));
                    }
                }
                if (focus > 0)
                {
                    Along(0, focus, false);
                    Along(focus, 1, true);
                }
                else
                {
                    Along(0, 1 + focus, true);
                    Along(1 + focus, 1, false);
                }
                var markup = new StringBuilder("<a:gradFill rotWithShape=\"").Append(turns).Append("\"><a:gsLst>");
                foreach (var (at, stop) in all)
                    markup.Append("<a:gs pos=\"").Append(Whole(at * 100000)).Append("\">").Append(stop).Append("</a:gs>");
                markup.Append("</a:gsLst>");
                if (kind is 4 or 7)
                {
                    markup.Append("<a:lin ang=\"").Append(Whole(((90 - angle) % 360 + 360) % 360 * 60000)).Append(kind == 7 ? "\" scaled=\"1\"/>" : "\"/>");
                }
                else
                {
                    markup.Append("<a:path path=\"").Append(kind == 6 ? "shape" : "rect").Append("\"><a:fillToRect");
                    void Side(string name, double value)
                    {
                        if (Whole(value * 100000) is var side && side != "0")
                            markup.Append(' ').Append(name).Append("=\"").Append(side).Append('"');
                    }
                    Side("l", (p[0x18D] ?? 0) / 65536.0);
                    Side("t", (p[0x18E] ?? 0) / 65536.0);
                    Side("r", 1 - (p[0x18F] ?? 0) / 65536.0);
                    Side("b", 1 - (p[0x190] ?? 0) / 65536.0);
                    markup.Append("/></a:path>");
                }
                return markup.Append("</a:gradFill>").ToString();
            }
        }

        string Patterned(ArtProperties p, string pattern, int color, int back) =>
            "<a:pattFill prst=\"" + pattern + "\"><a:fgClr>" + ColorMarkup(p, color) + "</a:fgClr><a:bgClr>" + ColorMarkup(p, back) + "</a:bgClr></a:pattFill>";

        /// <summary>
        /// The name of a pattern whose picture is one of the 48 of Office: 8 by 8 points in two colors, stored from the lowest
        /// row up. The dots of the picture's first color are the pattern's own.
        /// </summary>
        static string? Pattern(byte[] bitmap)
        {
            // A file's head of 14 bytes, the picture's of 40: 8 wide, 8 high, one bit a point, two colors, four bytes a row.
            if (bitmap.Length < 94 || bitmap[0] != 'B' || BinaryPrimitives.ReadInt32LittleEndian(bitmap.AsSpan(14)) != 40
                || BinaryPrimitives.ReadInt32LittleEndian(bitmap.AsSpan(18)) != 8 || BinaryPrimitives.ReadInt32LittleEndian(bitmap.AsSpan(22)) != 8
                || BinaryPrimitives.ReadInt16LittleEndian(bitmap.AsSpan(28)) != 1)
                return null;
            Span<byte> rows = stackalloc byte[8];
            for (var i = 0; i < 8; i++)
                rows[i] = (byte)~bitmap[62 + (7 - i) * 4];
            foreach (var (name, tile) in PatternPresets.Tiles)
            {
                if (rows.SequenceEqual(tile))
                    return name;
            }
            return null;
        }

        /// <summary>A picture a property names: by its number in the workbook's store, or in the property itself.</summary>
        ArtPicture? Blip(ArtProperties p, int id) => p.Data(id) is { } own ? ArtGroup.Blip(own) : p[id] is { } number ? Store.Picture(number) : null;

        // ------------------------------------------------------------------------------------------------------------
        // Lines

        static readonly string[] caps = ["rnd", "sq", "flat"];
        static readonly string[] dashes = ["solid", "sysDash", "sysDot", "sysDashDot", "sysDashDotDot", "dot", "dash", "lgDash", "dashDot", "lgDashDot", "lgDashDotDot"];
        static readonly string[] compounds = ["sng", "dbl", "thickThin", "thinThick", "tri"];
        static readonly string[] ends = ["none", "triangle", "stealth", "diamond", "oval", "arrow"];
        static readonly string[] sizes = ["sm", "med", "lg"];

        /// <summary>The line of a shape as the element of a name: how wide, its color, dashes, corners and ends.</summary>
        string Line(ArtProperties p, string element, bool round, string opening = "", bool own = false)
        {
            var markup = new StringBuilder("<" + element + opening);
            if ((p[0x1C4] ?? 0) != 0)
            {
                // Lines of a pattern or a picture lose it (measured).
                return markup.Append("/>").ToString();
            }
            markup.Append(" w=\"").Append(Whole(p[0x1CB] ?? 9525)).Append('"');
            if (p[0x1D7] is { } cap && (uint)cap < 3)
                markup.Append(" cap=\"").Append(caps[cap]).Append('"');
            if (p[0x1CD] is { } compound && (uint)compound < 5)
                markup.Append(" cmpd=\"").Append(compounds[compound]).Append('"');
            // Lines within the shape's bounds; those that must not be there say so (measured).
            if (p.Switch(0x1FF, 6) is { } inside)
                markup.Append(" algn=\"").Append(inside && p.Switch(0x1FF, 5) != false ? "in" : "ctr").Append('"');
            else if (p.Switch(0x1FF, 5) != null)
                markup.Append(" algn=\"ctr\"");
            markup.Append('>').Append(own ? "" : p.LinePattern != null ? Patterned(p, p.LinePattern, p[0x1C0] ?? Ink, Paper) : Solid(p, p[0x1C0] ?? Ink, p[0x1C1] ?? 65536));
            if (p[0x1CE] is { } dash && (uint)dash < 11)
                markup.Append("<a:prstDash val=\"").Append(dashes[dash]).Append("\"/>");
            markup.Append((p[0x1D6] ?? (round ? 2 : 1)) switch
            {
                0 => "<a:bevel/>",
                1 => "<a:miter lim=\"" + Whole((p[0x1CC] ?? 8 << 16) / 65536.0 * 100000) + "\"/>",
                _ => "<a:round/>",
            });
            End("a:headEnd", 0x1D0, 0x1D2, 0x1D3);
            End("a:tailEnd", 0x1D1, 0x1D4, 0x1D5);
            return markup.Append("</").Append(element).Append('>').ToString();

            void End(string name, int kind, int width, int length)
            {
                markup.Append('<').Append(name);
                if ((p[kind] ?? (p.Has(width) || p.Has(length) ? 0 : -1)) is >= 0 and < 6 and var end)
                {
                    markup.Append(" type=\"").Append(ends[end]).Append('"');
                    Size("w", p[width] ?? 1);
                    Size("len", p[length] ?? 1);
                }
                markup.Append("/>");
            }

            void Size(string name, int value) => markup.Append(' ').Append(name).Append("=\"").Append(sizes[Math.Clamp(value, 0, 2)]).Append('"');
        }

        // ------------------------------------------------------------------------------------------------------------
        // Shadows

        /// <summary>The shadow of a shape: an offset copy, to the lower right where nothing else is said.</summary>
        string Shadow(ArtProperties p)
        {
            double x = p[0x205] ?? 25400, y = p[0x206] ?? 25400;
            var markup = new StringBuilder("<a:outerShdw");
            if (x != 0 || y != 0)
            {
                var angle = Math.Atan2(y, x) * 180 / Math.PI;
                markup.Append(" dist=\"").Append(Whole(Math.Sqrt(x * x + y * y))).Append("\" dir=\"").Append(Whole((angle < 0 ? angle + 360 : angle) * 60000)).Append('"');
            }
            // One of another size or slant, and the corner it grows from.
            Part("sx", p[0x209]);
            Part("sy", p[0x20C]);
            Slant("kx", p[0x20A]);
            Slant("ky", p[0x20B]);
            var corner = (p[0x211] switch { > 0 => "b", < 0 => "t", _ => "" }) + (p[0x210] switch { > 0 => "r", < 0 => "l", _ => "" });
            markup.Append(" algn=\"").Append(corner.Length > 0 ? corner : "ctr").Append('"');
            // A shadow of another picture of the shape turns with it.
            if (p[0x200] != 3)
                markup.Append(" rotWithShape=\"0\"");
            return markup.Append('>').Append(ColorMarkup(p, p[0x201] ?? 0x808080, p[0x204] ?? 65536)).Append("</a:outerShdw>").ToString();

            void Part(string name, int? value)
            {
                if (value is { } part && part != 65536)
                    markup.Append(' ').Append(name).Append("=\"").Append(Whole(part * 100000.0 / 65536)).Append('"');
            }

            void Slant(string name, int? value)
            {
                if (value is { } part && part != 0)
                    markup.Append(' ').Append(name).Append("=\"").Append(Whole(Math.Atan(part / 65536.0) * 180 / Math.PI * 60000)).Append('"');
            }
        }

        // ------------------------------------------------------------------------------------------------------------
        // The whole look

        /// <summary>How a shape's own properties are written: what a thing of its kind has where they say nothing.</summary>
        /// <param name="Filled">Whether it is filled unless it says otherwise; so it is with everything but pictures and lines.</param>
        /// <param name="Lined">Whether it has a line unless it says otherwise.</param>
        /// <param name="Says">Whether a line that is not there is said to be missing even if the shape does not set it.</param>
        readonly record struct Usual(bool Filled, bool Lined, bool Says);

        /// <summary>
        /// The properties of a shape: where it lies, its form, its fill, line and shadow. What is switched off is kept in
        /// extensions, so that it comes back with its color when it is switched on.
        /// </summary>
        /// <param name="own">Whether it is a control that has its look from Excel alone: Excel names no color then (measured).</param>
        string Looks(ArtShape shape, string place, string form, bool round, Usual usual, string element, bool own = false)
        {
            var p = shape.Properties;
            var line = ArtForms.IsLine(shape.Form);
            var markup = new StringBuilder("<" + element + Tone(p) + ">").Append(place).Append(form);
            var extensions = new StringBuilder();
            if (line)
            {
                markup.Append("<a:noFill/>");
                extensions.Append(Extension(HiddenFill, "<a14:hiddenFill><a:noFill/></a14:hiddenFill>"));
            }
            else if (p.Switch(0x1BF, 4) ?? usual.Filled)
                markup.Append(own ? "<a:noFill/>" : Fill(p));
            else
            {
                markup.Append("<a:noFill/>");
                extensions.Append(Extension(HiddenFill, "<a14:hiddenFill>" + (own ? "<a:noFill/>" : Fill(p)) + "</a14:hiddenFill>"));
            }
            var lined = p.Switch(0x1FF, 3) ?? usual.Lined;
            if (lined)
                markup.Append(Line(p, "a:ln", round, own: own));
            else if (usual.Says || p.Switch(0x1FF, 3) != null)
            {
                markup.Append("<a:ln><a:noFill/></a:ln>");
                extensions.Append(Extension(HiddenLine, Line(p, "a14:hiddenLine", round)));
            }
            if (p.Switch(0x23F, 1) is { } shadow)
            {
                if (shadow)
                    markup.Append("<a:effectLst>").Append(Shadow(p)).Append("</a:effectLst>");
                else
                {
                    markup.Append("<a:effectLst/>");
                    extensions.Append(Extension(HiddenEffects, "<a14:hiddenEffects><a:effectLst>" + Shadow(p) + "</a:effectLst></a14:hiddenEffects>"));
                }
            }
            if (p.Switch(0x23F, 0) == true)
                extensions.Append(Extension(ShadowObscured, "<a14:shadowObscured val=\"1\"/>"));
            if (extensions.Length > 0)
                markup.Append("<a:extLst>").Append(extensions).Append("</a:extLst>");
            return markup.Append("</").Append(element).Append('>').ToString();
        }

        /// <summary>How a shape is drawn where there is only black and white.</summary>
        static string Tone(ArtProperties p) => " bwMode=\"" + ((p[0x304] ?? 1) switch
        {
            0 => "clr",
            2 => "gray",
            3 => "ltGray",
            4 => "invGray",
            5 => "grayWhite",
            6 => "blackGray",
            7 => "blackWhite",
            8 => "black",
            9 => "white",
            10 => "hidden",
            _ => "auto",
        }) + "\"";

        /// <summary>The form of a shape of a size, and whether its corners are round.</summary>
        static (string Markup, bool Round) Form(ArtShape shape, double width, double height)
        {
            if (shape.Form == 0 || ArtPath.Moved(shape.Form, shape.Properties) != null)
                return (ArtPath.Of(shape.Properties, shape.Form), true);
            if (ArtForms.Of(shape.Form) is { } form)
                return ("<a:prstGeom prst=\"" + form.Name + "\">" + ArtForms.Proportions(form, shape.Properties, width, height) + "</a:prstGeom>", form.Round);
            return ArtPath.Of(shape.Form, shape.Properties) is { } path ? (path, shape.Form is 19 or 23) : ("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>", false);
        }
    }
}
