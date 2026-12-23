using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    sealed partial class ShapeMarkup
    {
        /// <summary>The language of texts: the files do not tell it, and Excel writes that of the machine it runs on (measured).</summary>
        const string Language = "en-US";

        static readonly string[] alignments = ["l", "l", "ctr", "r", "just", "just", "just", "dist"];
        static readonly string[] anchors = ["t", "t", "ctr", "b", "ctr", "ctr", "ctr", "ctr"];

        static void Escaped(StringBuilder markup, string text)
        {
            foreach (var c in text)
            {
                // What markup cannot carry.
                if (c < ' ' && c != '\t' || c is '\uFFFE' or '\uFFFF')
                    continue;
                XmlOut.Escape(markup, c.ToString(), false);
            }
        }

        /// <summary>The text of a shape, or nothing where it has none.</summary>
        string Body(ArtShape shape)
        {
            // Older files tell that a shape may hold a text by the record they have for it.
            if (shape.Text is not { } text || text.Text.Length == 0 && (owner.book.Version >= XlsReader.Biff8 || shape.Form == 201))
                return "";
            var p = shape.Properties;
            var fonts = Fonts(text);
            var markup = new StringBuilder("<").Append(prefix).Append(":txBody><a:bodyPr");
            var fits = p.Switch(0x0BF, 1) == true;
            int horizontal = Math.Clamp(text.Horizontal, 0, 7), vertical = Math.Clamp(text.Vertical, 0, 7);
            if (fits)
                markup.Append(" wrap=\"none\"");
            else
            {
                markup.Append(" vertOverflow=\"clip\"");
                if (text.Rotation is >= 1 and <= 3)
                    markup.Append(text.Rotation == 1 ? " vert=\"wordArtVert\"" : text.Rotation == 2 ? " vert=\"vert270\"" : " vert=\"vert\"");
                markup.Append(shape.Object is { Kind: XlsObject.GroupBox } ? " wrap=\"none\"" : " wrap=\"square\"");
            }
            var (left, top, right, bottom) = p.Switch(0x0BF, 3) == false
                ? (p[0x081] ?? 91440, p[0x082] ?? 45720, p[0x083] ?? 91440, p[0x084] ?? 45720)
                : text.Text.Length == 0 ? (18288, 0, 0, 0) : Margins(Font(fonts[0].Font), horizontal, vertical, text.Rotation);
            markup.Append(" lIns=\"").Append(left).Append("\" tIns=\"").Append(top).Append("\" rIns=\"").Append(right).Append("\" bIns=\"").Append(bottom).Append('"');
            // For a turned text the sides change places: one turned to the left reads upward, and its first line is the leftmost.
            var (along, across) = text.Rotation switch
            {
                2 => (vertical switch { 0 or 1 => 3, 3 => 1, _ => vertical }, horizontal),
                3 => (vertical, horizontal switch { 0 or 1 => 3, 3 => 1, _ => horizontal }),
                _ => (horizontal, vertical),
            };
            if (across != 0)
                markup.Append(" anchor=\"").Append(anchors[across]).Append('"');
            markup.Append(" upright=\"1\"");
            markup.Append(fits ? "><a:spAutoFit/></a:bodyPr>" : "/>").Append("<a:lstStyle/>");

            var head = "<a:pPr" + (along != 0 ? " algn=\"" + alignments[along] + "\"" : "") + " rtl=\"" + (p[0x08B] == 1 ? "1" : "0") + "\"><a:defRPr sz=\"1000\"/></a:pPr>";
            if (text.Formula != null)
            {
                // The text of a cell stands in a field.
                var number = (uint)shape.Id;
                markup.Append("<a:p>").Append(head).Append("<a:fld id=\"{").Append(number.ToString("X8", CultureInfo.InvariantCulture)).Append("-0000-4000-8000-000000000000}\" type=\"TxLink\">");
                Characters(markup, "a:rPr", fonts[0].Font);
                markup.Append("<a:t>");
                Escaped(markup, text.Text);
                markup.Append("</a:t></a:fld>");
                Characters(markup, "a:endParaRPr", fonts[0].Font);
                return markup.Append("</a:p></").Append(prefix).Append(":txBody>").ToString();
            }
            var run = 0;
            for (var start = 0; start <= text.Text.Length;)
            {
                var end = text.Text.AsSpan(start).IndexOfAny('\r', '\n');
                end = end < 0 ? text.Text.Length : start + end;
                markup.Append("<a:p>").Append(head);
                int? font = null;
                for (var at = start; at < end;)
                {
                    while (run + 1 < fonts.Count && fonts[run + 1].At <= at)
                        run++;
                    var until = run + 1 < fonts.Count ? Math.Min(fonts[run + 1].At, end) : end;
                    font = fonts[run].Font;
                    markup.Append("<a:r>");
                    Characters(markup, "a:rPr", fonts[run].Font);
                    markup.Append("<a:t>");
                    Escaped(markup, text.Text[at..until]);
                    markup.Append("</a:t></a:r>");
                    at = until;
                }
                // The font of the end of a line is told where it differs from the last one's, or there is none before it.
                var after = run;
                while (after + 1 < fonts.Count && fonts[after + 1].At <= end)
                    after++;
                if (text.Text.Length == 0)
                    markup.Append("<a:endParaRPr lang=\"" + Language + "\"/>");
                else if (font == null || end < text.Text.Length && fonts[after].Font != font)
                    Characters(markup, "a:endParaRPr", fonts[after].Font);
                markup.Append("</a:p>");
                if (end == text.Text.Length)
                    break;
                start = text.Text[end] == '\r' && end + 1 < text.Text.Length && text.Text[end + 1] == '\n' ? end + 2 : end + 1;
            }
            return markup.Append("</").Append(prefix).Append(":txBody>").ToString();
        }

        /// <summary>The fonts of a text by the places they start at, the first at the text's own start.</summary>
        static List<(int At, int Font)> Fonts(XlsTextBox text)
        {
            var fonts = new List<(int At, int Font)>();
            foreach (var run in text.Runs ?? [])
            {
                if (fonts.Count == 0 || run.At > fonts[^1].At)
                    fonts.Add(fonts.Count == 0 ? (0, run.Font) : run);
            }
            if (fonts.Count == 0)
                fonts.Add((0, text.EmptyFont));
            return fonts;
        }

        XlsxStyles styles => owner.styles;

        /// <summary>The font of the controls of Windows, which Excel gives those whose file names none (measured).</summary>
        static readonly XlsFont controls = new() { Name = "Segoe UI", Height = 160, Color = 0x7FFF };

        XlsFont? Font(int index) => index == XlsTextBox.OfControls ? controls : styles.Font(index);

        /// <summary>
        /// The room Excel leaves around a text of its own accord, on the sides the text leans to (measured, with six fonts
        /// in six sizes): beside it a quarter of the width of a digit and one more pixel, three at least; above and below it
        /// two pixels and what the font has below its line, by halves. Letters one below the other have none above or below.
        /// </summary>
        static (int Left, int Top, int Right, int Bottom) Margins(XlsFont? font, int horizontal, int vertical, int rotation)
        {
            font ??= new XlsFont();
            var size = font.Height / 20.0;
            var digit = TextMeasurer.Default.Font(font.Name, size, font.Weight >= 600, font.Italic).DigitWidth;
            var below = Printing.PrintMetrics.Vertical(Printing.PrintMetrics.Font(font.Name, font.Family, font.Weight >= 600, font.Italic).Data, TextMeasurer.PixelsPerEm(size)).Descent;
            int beside = Math.Max(3, 1 + (int)Math.Ceiling(digit / 4.0)) * 9144, above = (below + 2) * 4572;
            // Lowered letters reach a fifth of their size further down.
            if (font.Script == 2)
                above += TextMeasurer.PixelsPerEm(size) / 5 * 4572;
            var upright = rotation == 1;
            return (horizontal != 3 ? beside : 0, upright || vertical is 0 or 3 ? 0 : above, horizontal is 0 or 1 ? 0 : beside, upright || vertical is 0 or 1 ? 0 : above);
        }

        /// <summary>The look of characters: every property, as Excel writes it.</summary>
        void Characters(StringBuilder markup, string element, int index)
        {
            var font = Font(index) ?? new XlsFont();
            markup.Append('<').Append(element).Append(" lang=\"" + Language + "\" sz=\"").Append(font.Height * 5).Append("\" b=\"").Append(font.Weight >= 600 ? '1' : '0')
                .Append("\" i=\"").Append(font.Italic ? '1' : '0').Append("\" u=\"").Append((font.Underline & 3) switch { 1 => "sng", 2 => "dbl", _ => "none" })
                .Append("\" strike=\"").Append(font.Strike ? "sngStrike" : "noStrike").Append("\" baseline=\"").Append(font.Script switch { 1 => "30000", 2 => "-25000", _ => "0" })
                .Append("\"><a:solidFill><a:srgbClr val=\"").Append((font.Color == 0x7FFF ? 0u : PaletteColor(font.Color)).ToString("X6", CultureInfo.InvariantCulture))
                .Append("\"/></a:solidFill>");
            Typeface(markup, "latin", font.Name);
            // The other kinds of writing: East Asian fonts say so themselves, signs have none, and texts of older files neither (measured).
            if (owner.book.Version < XlsReader.Biff8 && index != XlsTextBox.OfControls)
            {
            }
            else if (font.Charset is 128 or 129 or 134 or 136)
                Typeface(markup, "ea", font.Name);
            else if (font.Charset != 2)
                Typeface(markup, "cs", font.Name);
            markup.Append("</").Append(element).Append('>');
        }

        static void Typeface(StringBuilder markup, string kind, string name) =>
            markup.Append("<a:").Append(kind).Append(" typeface=\"").Append(XmlOut.Escape(Clean(name), attribute: true)).Append("\"/>");

        /// <summary>A text without the characters markup cannot carry: those of control, and halves of pairs.</summary>
        public static string Clean(string text)
        {
            StringBuilder? clean = null;
            for (var i = 0; i < text.Length; i++)
            {
                var pair = i + 1 < text.Length && char.IsSurrogatePair(text[i], text[i + 1]);
                if (pair || XmlConvert.IsXmlChar(text[i]))
                {
                    clean?.Append(text, i, pair ? 2 : 1);
                    i += pair ? 1 : 0;
                }
                else
                    clean ??= new StringBuilder(text, 0, i, text.Length);
            }
            return clean?.ToString() ?? text;
        }

        // ------------------------------------------------------------------------------------------------------------
        // Texts drawn along a path

        /// <summary>The text of a shape that is one ("WordArt"): its fill, line and shadow are those of the letters.</summary>
        string Words(ArtShape shape, double width, double height)
        {
            var p = shape.Properties;
            var markup = new StringBuilder("<").Append(prefix).Append(":txBody><a:bodyPr");
            if (p.Switch(0x0FF, 13) == true)
                markup.Append(" vert=\"wordArtVert\"");
            markup.Append(" wrap=\"none\" fromWordArt=\"1\">").Append(ArtForms.Words(shape.Form, p, width, height)).Append("</a:bodyPr><a:lstStyle/>");
            var size = Math.Clamp((p[0x0C3] ?? 36 << 16) / 65536.0, 1, 4000);
            var spacing = ((p[0x0C4] ?? 65536) / 65536.0 - 1) * size * 100;
            var look = new StringBuilder(" lang=\"" + Language + "\" sz=\"").Append(Whole(size * 100)).Append('"');
            if (p.Switch(0x0FF, 5) == true)
                look.Append(" b=\"1\"");
            if (p.Switch(0x0FF, 4) == true)
                look.Append(" i=\"1\"");
            if (ArtForms.Kerned(shape.Form))
                look.Append(" kern=\"10\"");
            look.Append(" spc=\"").Append(Whole(spacing)).Append("\">");
            look.Append(p.Switch(0x1FF, 3) != false ? Line(p, "a:ln", true) : "<a:ln><a:noFill/></a:ln>");
            look.Append(p.Switch(0x1BF, 4) != false ? Fill(p) : "<a:noFill/>");
            if (p.Switch(0x23F, 1) == true)
                look.Append("<a:effectLst>").Append(Shadow(p)).Append("</a:effectLst>");
            Typeface(look, "latin", p.Text(0x0C5) ?? "Times New Roman");
            var text = (p.Text(0x0C0) ?? "").Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
            foreach (var line in text.Split('\n'))
            {
                markup.Append("<a:p><a:pPr algn=\"").Append((p[0x0C2] ?? 1) switch { 2 => "l", 3 => "r", 0 or 4 or 5 => "just", _ => "ctr" }).Append("\" rtl=\"0\"><a:buNone/></a:pPr>");
                if (line.Length > 0)
                {
                    markup.Append("<a:r><a:rPr").Append(look).Append("</a:rPr><a:t>");
                    Escaped(markup, line);
                    markup.Append("</a:t></a:r>");
                }
                else
                    markup.Append("<a:endParaRPr").Append(look).Append("</a:endParaRPr>");
                markup.Append("</a:p>");
            }
            return markup.Append("</").Append(prefix).Append(":txBody>").ToString();
        }
    }
}
