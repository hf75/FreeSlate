using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    sealed partial class ShapeMarkup
    {
        // ------------------------------------------------------------------------------------------------------------
        // Shapes in the older markup (VML), which notes stand in alone and controls and embedded objects a second time

        static string Points(double pixels) => (pixels * 0.75).ToString("0.##", CultureInfo.InvariantCulture) + "pt";

        /// <summary>A color as the older markup writes it; one of the palette is followed by its number there.</summary>
        string OldColor(ArtProperties p, int value)
        {
            // One made from another of the shape is told by how it is made, and changes with that.
            if ((value & 0x1000_00FF) is 0x1000_00F0 or 0x1000_00F2 && (value >> 8 & 0x0F) is <= 2 and var made)
            {
                var of = (value & 0xFF) == 0xF0 ? "fill" : "line";
                return made == 0 ? of : of + (made == 1 ? " darken(" : " lighten(") + (value >> 16 & 0xFF).ToString(CultureInfo.InvariantCulture) + ")";
            }
            var (color, index, _, _) = Color(p, value);
            var name = index switch
            {
                64 => "windowText",
                65 => "window",
                67 => "buttonFace",
                80 => "infoBackground",
                81 => "infoText",
                _ => "#" + color.ToString("x6", CultureInfo.InvariantCulture),
            };
            return index >= 0 ? name + " [" + index.ToString(CultureInfo.InvariantCulture) + "]" : name;
        }

        static readonly string[] oldDashes = ["", "shortDash", "shortDot", "shortDashDot", "shortDashDotDot", "dot", "dash", "longDash", "dashDot", "longDashDot", "longDashDotDot"];
        static readonly string[] oldCompounds = ["", "thinThin", "thickThin", "thinThick", "thickBetweenThin"];

        /// <summary>
        /// A shape of a sheet in the older markup. What it says of the look follows the shape's properties one by one, as
        /// Excel writes it (measured with the 700 notes, controls and objects of the test files).
        /// </summary>
        /// <param name="box">Where it lies, in pixels.</param>
        /// <param name="order">Its number among the shapes of the sheet's older drawing, the hindmost first.</param>
        /// <param name="data">What it is to Excel: its element ClientData.</param>
        /// <param name="active">The name of an ActiveX control, which is the id of its shape; null for other objects.</param>
        public string Old(ArtShape shape, (double Left, double Top, double Width, double Height) box, int order, bool hidden, string data, string? active = null)
        {
            var p = shape.Properties;
            var control = shape.Form == 201;
            var frame = shape.Form == 75;
            const int Callouts = 0x37F, Inner = 4;
            var markup = new StringBuilder("<v:shape id=\"").Append(active != null ? active + "\" o:spid=\"" : "").Append("_x0000_s").Append(shape.Id).Append("\" type=\"#_x0000_t").Append(shape.Form);
            var isFormed = !control && !frame && shape.Form != ShapeForms.TextBox;
            if (isFormed)
                Formed(markup, shape);
            markup.Append("\" style=\"position:absolute;margin-left:").Append(Points(box.Left)).Append(";margin-top:").Append(Points(box.Top))
                .Append(";width:").Append(Points(box.Width)).Append(";height:").Append(Points(box.Height)).Append(";z-index:").Append(order);
            if (!frame && !control)
                markup.Append(hidden ? ";visibility:hidden" : ";visibility:visible");
            else if (hidden)
                markup.Append(";visibility:hidden");
            markup.Append(p[0x085] switch { 1 => ";mso-wrap-style:tight", 2 => ";mso-wrap-style:none", _ => "" })
                .Append(p[0x087] switch { 1 => ";v-text-anchor:middle", 2 => ";v-text-anchor:bottom", _ => "" }).Append('"');
            if (p.Switch(0x3BF, 3) == true)
                markup.Append(" o:button=\"t\"");
            if (p.Switch(0x3BF, 15) == false)
                markup.Append(" o:allowincell=\"f\"");
            // The frame of a picture has neither fill nor line of its own accord, the others have both.
            // Nor has an outline that is more a line than a field a fill, unless it says so.
            if (p.Switch(0x1BF, 4) is { } filled && filled == (frame || isFormed && ArtForms.IsOpen(shape.Form)))
                markup.Append(filled ? " filled=\"t\"" : " filled=\"f\"");
            if (p[0x181] is { } fill)
                markup.Append(" fillcolor=\"").Append(OldColor(p, fill)).Append('"');
            if (p.Switch(0x1FF, 3) is { } lined && lined == frame)
                markup.Append(lined ? " stroked=\"t\"" : " stroked=\"f\"");
            if (p[0x1C0] is { } line)
                markup.Append(" strokecolor=\"").Append(OldColor(p, line)).Append('"');
            if (p[0x1CB] is { } wide)
                markup.Append(" strokeweight=\"").Append((wide / 12700.0).ToString("0.##", CultureInfo.InvariantCulture)).Append("pt\"");
            var automatic = p.Switch(0x0BF, 3) == true;
            if (automatic)
                markup.Append(" o:insetmode=\"auto\"");
            markup.Append('>');

            OldFill(markup, p);
            var stroke = (p[0x1C1] is { } through ? " opacity=\"" + Share(through) + "\"" : "") + (p[0x1CE] is > 0 and <= 10 and var dash ? " dashstyle=\"" + oldDashes[dash] + "\"" : "") + (p[0x1CD] is > 0 and <= 4 and var compound ? " linestyle=\"" + oldCompounds[compound] + "\"" : "");
            if (stroke.Length > 0)
                markup.Append("<v:stroke").Append(stroke).Append("/>");
            if (p.Has(0x23F) && !frame || p.Switch(0x23F, 1) == true)
            {
                markup.Append("<v:shadow");
                if (p.Switch(0x23F, 1) == true)
                    markup.Append(" on=\"t\"");
                if (p[0x201] is { } shadow)
                    markup.Append(" color=\"").Append(OldColor(p, shadow)).Append('"');
                if (p[0x204] is { } pale)
                    markup.Append(" opacity=\"").Append(Share(pale)).Append('"');
                if (p.Has(0x205) || p.Has(0x206))
                    markup.Append(" offset=\"").Append(Inch(p[0x205] ?? 25400)).Append(',').Append(Inch(p[0x206] ?? 25400)).Append('"');
                if (p.Switch(0x23F, 0) == true)
                    markup.Append(" obscured=\"t\"");
                markup.Append("/>");
            }
            if (control && p.Has(0x17F))
                markup.Append("<v:path shadowok=\"t\" strokeok=\"t\" fillok=\"t\"/>");
            else if (!control && !frame)
                markup.Append("<v:path").Append(p.Switch(0x1FF, 4) == true ? " arrowok=\"t\"" : "").Append(" o:connecttype=\"none\"/>");
            if (control && active == null)
                markup.Append("<o:lock v:ext=\"edit\" rotation=\"t\"").Append(p.Switch(0x07F, 2) == true ? " text=\"t\"" : "").Append("/>");
            else if (frame && p.Switch(0x07F, 7) == false)
                markup.Append("<o:lock v:ext=\"edit\" aspectratio=\"f\"/>");
            if ((frame || active != null) && Blip(p, 0x104) is { } picture)
                markup.Append("<v:imagedata o:relid=\"").Append(Embed(picture)).Append("\" o:title=\"").Append(XmlOut.Escape(Clean(p.Text(0x105) ?? ""), attribute: true)).Append("\"/>");
            if (!frame && (!control || shape.Text != null))
            {
                markup.Append("<v:textbox");
                // Which way the lines of the text run says the shape or, where it does not, the record of its text.
                var flow = (p[0x088] ?? (shape.Text?.Rotation ?? 0) switch { 1 => 5, 2 => 2, 3 => 3, _ => 0 }) switch
                {
                    1 => "layout-flow:vertical-ideographic",
                    2 => "layout-flow:vertical;mso-layout-flow-alt:bottom-to-top",
                    3 => "layout-flow:vertical",
                    4 => "layout-flow:horizontal-ideographic",
                    5 => "layout-flow:vertical;mso-layout-flow-alt:top-to-bottom",
                    _ => "",
                };
                var styled = string.Join(';', new[] { control ? "" : flow, p[0x08B] == 2 ? "mso-direction-alt:auto" : "", p.Switch(0x0BF, 1) == true ? "mso-fit-shape-to-text:t" : "" }.Where(s => s.Length > 0));
                if (styled.Length > 0)
                    markup.Append(" style=\"").Append(styled).Append('"');
                // The four sides, those at the end left out of which nothing is said.
                var sides = Enumerable.Range(0x081, Inner).Select(id => p[id] is { } side ? Inch(side) : "").ToList();
                while (sides.Count > 0 && sides[^1].Length == 0)
                    sides.RemoveAt(sides.Count - 1);
                if (sides.Count > 0)
                    markup.Append(" inset=\"").AppendJoin(',', sides).Append('"');
                if (control)
                    markup.Append(" o:singleclick=\"f\"");
                markup.Append("><div style=\"text-align:").Append((shape.Text?.Horizontal ?? 1) switch { 2 => "center", 3 => "right", 4 => "justify", 7 => "distribute", _ => "left" }).Append("\">");
                // The text of a note stands in the sheet's list of notes.
                if (control)
                    OldText(markup, shape.Text!);
                markup.Append("</div></v:textbox>");
            }
            if (p.Switch(Callouts, 2) == true || p.Switch(Callouts, 3) == true)
                markup.Append("<o:callout v:ext=\"edit\"").Append(p.Switch(Callouts, 3) == true ? " minusx=\"t\"" : "").Append(p.Switch(Callouts, 2) == true ? " minusy=\"t\"" : "").Append("/>");
            return markup.Append(data).Append("</v:shape>").ToString();
        }

        static string Inch(int size) => (size / 12700.0).ToString("0.##", CultureInfo.InvariantCulture) + "pt";

        /// <summary>A part of a whole in 65,536ths: ".25", or with an f behind where it is not so round.</summary>
        static string Share(int part) => part % 655.36 == 0 || part * 100L % 65536 == 0 ? (part / 65536.0).ToString("0.##", CultureInfo.InvariantCulture) : part.ToString(CultureInfo.InvariantCulture) + "f";

        /// <summary>What a shape says of its outline, behind the type it names: the number of the form, by which Excel knows it whatever the type says (measured), its proportions, or a way of its own.</summary>
        static void Formed(StringBuilder markup, ArtShape shape)
        {
            var p = shape.Properties;
            markup.Append("\" o:spt=\"").Append(shape.Form);
            var numbers = Enumerable.Range(0x147, 8).Select(id => p[id]?.ToString(CultureInfo.InvariantCulture) ?? "").ToList();
            while (numbers.Count > 0 && numbers[^1].Length == 0)
                numbers.RemoveAt(numbers.Count - 1);
            if (numbers.Count > 0)
                markup.Append("\" adj=\"").AppendJoin(',', numbers);
            if (ArtPath.Moved(shape.Form, p) is { } moved)
            {
                string At(int i) => string.Create(CultureInfo.InvariantCulture, $"{moved[i].X:0.##},{moved[i].Y:0.##}");
                string Along(int i) => "wr" + string.Join(',', Enumerable.Range(i, 4).Select(At));
                markup.Append(CultureInfo.InvariantCulture, $"\" coordsize=\"{(p[0x142] ?? 21600) - (p[0x140] ?? 0)},{(p[0x143] ?? 21600) - (p[0x141] ?? 0)}\" path=\"{Along(0)}nfe{Along(4)}l{At(8)}nsxe");
            }
            else if (p.Has(0x145) && System.Xml.Linq.XElement.Parse("<x xmlns:a=\"" + Ns.A + "\">" + ArtPath.Of(p) + "</x>").Elements().First() is { Name.LocalName: "custGeom" } own)
                markup.Append("\" coordsize=\"21600,21600\" path=\"").Append(Objects.LegacyKinds.Path(Drawing.Geometry.GeometryDefinition.Parse(own)));
        }

        /// <summary>The fill of a shape but for its plain color: the second color, a shade, a picture.</summary>
        void OldFill(StringBuilder markup, ArtProperties p)
        {
            var inside = new StringBuilder();
            var center = "";
            if (p[0x182] is { } through)
                inside.Append(" opacity=\"").Append(Share(through)).Append('"');
            if (p[0x183] is { } back)
                inside.Append(" color2=\"").Append(OldColor(p, back)).Append('"');
            if (p[0x184] is { } through2)
                inside.Append(" o:opacity2=\"").Append(Share(through2)).Append('"');
            var kind = p[0x180] ?? 0;
            if (kind is 1 or 2 or 3 && Blip(p, 0x186) is { } picture)
            {
                inside.Append(" o:relid=\"").Append(Embed(picture)).Append("\" o:title=\"").Append(XmlOut.Escape(Clean(p.Text(0x187) ?? ""), attribute: true))
                    .Append('"').Append(p.Switch(0x1BF, 6) == true ? " recolor=\"t\"" : "").Append(p.Switch(0x1BF, 5) is { } turns ? turns ? " rotate=\"t\"" : " rotate=\"f\"" : "")
                    .Append(" type=\"").Append(kind switch { 1 => "pattern", 2 => "tile", _ => "frame" }).Append('"');
            }
            else if (kind is >= 4 and <= 7)
            {
                if (p[0x18B] is { } angle && angle != 0)
                    inside.Append(" angle=\"").Append(Whole(angle / 65536.0)).Append('"');
                if (p[0x18C] is { } focus && focus != 0)
                    inside.Append(" focus=\"").Append(focus).Append("%\"");
                // The inner field a gradient begins or ends at has its four sides here, a corner and a size there.
                var (left, top, right, bottom) = (p[0x18D] ?? 0, p[0x18E] ?? 0, p[0x18F] ?? 0, p[0x190] ?? 0);
                if ((left, top, right, bottom) != (0, 0, 0, 0))
                    inside.Append(" focusposition=\"").Append(Two(left, top)).Append("\" focussize=\"").Append(Two(right - left, bottom - top)).Append('"');
                if (Shades(p) is { Length: > 0 } shades)
                    inside.Append(" colors=\"").Append(shades).Append('"');
                if (p[0x19C] is { } way)
                    inside.Append(" method=\"").Append((way & 3) switch { 0 => "none", 1 => "linear", 2 => "sigma", _ => "linear sigma" }).Append('"');
                inside.Append(kind is 5 or 6 ? " type=\"gradientRadial\"" : " type=\"gradient\"");
                if (kind is 4 or 5)
                    center = "<o:fill v:ext=\"view\" type=\"" + (kind == 4 ? "gradientUnscaled" : "gradientCenter") + "\"/>";
                static string Two(int x, int y) => (x == 0 ? "" : Share(x)) + (y == 0 ? "" : "," + Share(y));
            }
            if (p.Switch(0x1BF, 0) == true)
                inside.Append(" o:detectmouseclick=\"t\"");
            if (inside.Length > 0)
                markup.Append("<v:fill").Append(inside).Append(center.Length > 0 ? ">" + center + "</v:fill>" : "/>");
        }

        /// <summary>The colors of a gradient that has more than two, each with its place: "0 #03d4a8;.25 #21d6e0;1 #005cbf".</summary>
        string Shades(ArtProperties p)
        {
            if (p.Data(0x197) is not { Length: > 6 } data || System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(4)) != 8)
                return "";
            var count = Math.Min(System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(data), (data.Length - 6) / 8);
            int Number(int at) => System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(at));
            return string.Join(';', Enumerable.Range(0, count).Select(i => Share(Number(10 + i * 8)) + " " + OldColor(p, Number(6 + i * 8))));
        }

        /// <summary>The text of a control, each part of it in its font, whose color is a number of the palette.</summary>
        void OldText(StringBuilder markup, XlsTextBox text)
        {
            var fonts = Fonts(text);
            for (var i = 0; i < fonts.Count; i++)
            {
                var until = i + 1 < fonts.Count ? Math.Min(fonts[i + 1].At, text.Text.Length) : text.Text.Length;
                if (fonts[i].At >= until)
                    continue;
                var font = Font(fonts[i].Font) ?? new XlsFont();
                markup.Append("<font face=\"").Append(XmlOut.Escape(Clean(font.Name), attribute: true)).Append("\" size=\"").Append(font.Height).Append("\" color=\"")
                    .Append(font.Color == 0x7FFF ? "auto" : font.Color.ToString(CultureInfo.InvariantCulture)).Append("\">");
                var ends = "</font>";
                void Within(bool has, string element)
                {
                    if (!has)
                        return;
                    markup.Append('<').Append(element).Append('>');
                    ends = "</" + element + ">" + ends;
                }
                Within(font.Weight >= 600, "b");
                Within(font.Italic, "i");
                Within(font.Underline != 0, "u");
                Within(font.Strike, "s");
                Within(font.Script == 1, "sup");
                Within(font.Script == 2, "sub");
                var lines = text.Text[fonts[i].At..until].Split('\n');
                for (var l = 0; l < lines.Length; l++)
                {
                    if (l > 0)
                        markup.Append("<br/>");
                    Escaped(markup, lines[l].Trim('\r'));
                }
                markup.Append(ends);
            }
        }

        /// <summary>
        /// The place of a control or an embedded object in the drawing: a hidden shape that names the one of the older markup
        /// it stands for (measured; programs that know the newer markup alone find the object by it).
        /// </summary>
        /// <param name="place">Its place among the shapes of a group; nothing for one that stands on the sheet itself, whose place its anchor tells.</param>
        public string Hidden(ArtShape shape, string? place = null)
        {
            var name = Named(shape, true);
            var markup = new StringBuilder("<").Append(prefix).Append(":sp macro=\"\" textlink=\"\"><").Append(prefix).Append(":nvSpPr>").Append(name).Append('<').Append(prefix).Append(":cNvSpPr/></")
                .Append(prefix).Append(":nvSpPr>");
            const string plain = "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";
            place ??= "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm>";
            if (shape.Object?.Kind == XlsObject.Button)
            {
                // A button draws itself.
                const string line = " w=\"9525\"><a:miter lim=\"800000\"/><a:headEnd/><a:tailEnd/>";
                markup.Append('<').Append(prefix).Append(":spPr bwMode=\"auto\">").Append(place).Append(plain).Append("<a:noFill/>")
                    .Append(owner.book.Version >= XlsReader.Biff8 ? "<a:ln" + line + "</a:ln>"
                        : "<a:ln><a:noFill/></a:ln><a:extLst>" + Extension(HiddenLine, "<a14:hiddenLine" + line.Replace("><a:miter", "><a:noFill/><a:miter") + "</a14:hiddenLine>") + "</a:extLst>")
                    .Append("</").Append(prefix).Append(":spPr>");
            }
            else
                markup.Append(Looks(shape, place, plain, false, new Usual(shape.Object?.Kind != XlsObject.ListBox, true, true), prefix + ":spPr", shape.Form == 201 && shape.Object?.Kind is not (XlsObject.CheckBox or XlsObject.RadioButton)));
            return markup.Append(Body(shape)).Append("</").Append(prefix).Append(":sp>").ToString();
        }
    }
}
