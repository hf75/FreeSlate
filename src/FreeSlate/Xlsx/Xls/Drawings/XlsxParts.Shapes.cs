using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    /// <summary>The pictures the drawings of the workbook share.</summary>
    ArtGroup pictures => sharedPictures ??= ArtGroup.Read(book.DrawingGroup);
    ArtGroup? sharedPictures;

    readonly Dictionary<string, string> media = [];
    readonly HashSet<string> mediaKinds = [];

    /// <summary>The place of a picture among the parts, as those beside the folder of pictures name it; equal ones are one part.</summary>
    string Media(ArtPicture picture)
    {
        if (picture.Part != null)
            return picture.Part;
        var sum = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(picture.Bytes)) + picture.Extension;
        if (!media.TryGetValue(sum, out var part))
        {
            var name = "image" + (media.Count + 1).ToString(CultureInfo.InvariantCulture) + "." + picture.Extension;
            media[sum] = part = "../media/" + name;
            Entry("xl/media/" + name, picture.Bytes);
            if (mediaKinds.Add(picture.Extension))
                types.Append("<Default Extension=\"").Append(picture.Extension).Append("\" ContentType=\"").Append(picture.ContentType).Append("\"/>");
        }
        return picture.Part = part;
    }

    /// <param name="owner">The writer of the workbook.</param>
    /// <param name="sheet">The number of the sheet, for the cells shapes are tied to.</param>
    /// <param name="prefix">The prefix of the drawing's own elements: "xdr" on a sheet, "cdr" in a chart.</param>
    /// <param name="relate">Gives the drawing a relationship of a type to a target, outside the package or in it.</param>
    /// <param name="stands">Which shapes of a group are controls that stand in the sheet's list as well; null for none.</param>
    sealed partial class ShapeMarkup(XlsxParts owner, int sheet, string prefix, Func<string, string, bool, string> relate, Func<ArtShape, bool>? stands = null)
    {
        readonly Dictionary<string, string> embedded = [];

        /// <summary>The relationship of a picture; one for all shapes of the drawing that show it.</summary>
        string Embed(ArtPicture picture)
        {
            var part = owner.Media(picture);
            if (!embedded.TryGetValue(part, out var id))
                embedded[part] = id = relate(OfficeRelationships + "/image", part, false);
            return id;
        }

        /// <summary>A shape in a box: in EMU of the sheet or, in a group, in the group's own coordinates.</summary>
        public string Shape(ArtShape shape, double left, double top, double width, double height, bool grouped = false)
        {
            if (shape.Shapes != null)
                return Group(shape, left, top, width, height);
            if (Kept(shape, grouped) is { } kept)
                return kept;
            // The balloon of Excel 5.0 is told with its pointer, which takes a sixth of the height (measured).
            if (shape.Form == 17)
                height *= 5 / 6.0;
            var place = Transform(shape, left, top, width, height);
            if (shape.Properties[0x104] is not (null or 0) || shape.Picture != null || Linked(shape.Properties) != null)
                return Picture(shape, place, width, height);

            var p = shape.Properties;
            var words = ArtForms.IsWords(shape.Form);
            var line = ArtForms.IsLine(shape.Form);
            if (shape.Start != null || shape.End != null)
                return Connector(shape, place, width, height);
            var markup = new StringBuilder("<").Append(prefix).Append(":sp macro=\"").Append(Macro(shape)).Append("\" textlink=\"").Append(Cell(shape)).Append('"');
            Published(markup, shape);
            markup.Append("><").Append(prefix).Append(":nvSpPr>").Append(Named(shape)).Append('<').Append(prefix).Append(":cNvSpPr");
            if (shape.Form == 202)
                markup.Append(" txBox=\"1\"");
            markup.Append("><a:spLocks").Append(Locks(shape, words, line)).Append("/></").Append(prefix).Append(":cNvSpPr></").Append(prefix).Append(":nvSpPr>");
            if (words)
            {
                // The look belongs to the letters; the shape itself is a plain rectangle.
                markup.Append('<').Append(prefix).Append(":spPr").Append(Tone(p)).Append('>').Append(place).Append("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></")
                    .Append(prefix).Append(":spPr>").Append(Words(shape, width, height));
            }
            else
            {
                var (form, round) = Form(shape, width, height);
                // The frame of a picture that is not there has neither fill nor line.
                var frame = shape.Form == 75;
                markup.Append(Looks(shape, place, form, round, new Usual(!frame && !ArtForms.IsOpen(shape.Form), !frame, Drawn(p)), prefix + ":spPr")).Append(Body(shape));
            }
            return markup.Append("</").Append(prefix).Append(":sp>").ToString();
        }

        /// <summary>A line that is tied to other shapes: at which of their points it begins and ends.</summary>
        string Connector(ArtShape shape, string place, double width, double height)
        {
            var markup = new StringBuilder("<").Append(prefix).Append(":cxnSp macro=\"").Append(Macro(shape)).Append('"');
            Published(markup, shape);
            markup.Append("><").Append(prefix).Append(":nvCxnSpPr>").Append(Named(shape)).Append('<').Append(prefix).Append(":cNvCxnSpPr><a:cxnSpLocks").Append(Locks(shape, false, true)).Append("/>");
            if (shape.Start is { } start)
                markup.Append("<a:stCxn id=\"").Append(start.Shape).Append("\" idx=\"").Append(start.Site).Append("\"/>");
            if (shape.End is { } end)
                markup.Append("<a:endCxn id=\"").Append(end.Shape).Append("\" idx=\"").Append(end.Site).Append("\"/>");
            markup.Append("</").Append(prefix).Append(":cNvCxnSpPr></").Append(prefix).Append(":nvCxnSpPr>");
            var (form, round) = Form(shape, width, height);
            return markup.Append(Looks(shape, place, form, round, new Usual(true, true, false), prefix + ":spPr")).Append("</").Append(prefix).Append(":cxnSp>").ToString();
        }

        string Group(ArtShape group, double left, double top, double width, double height)
        {
            var (x1, y1, x2, y2) = group.Space;
            var space = "<a:chOff x=\"" + Whole(x1) + "\" y=\"" + Whole(y1) + "\"/><a:chExt cx=\"" + Whole((double)x2 - x1) + "\" cy=\"" + Whole((double)y2 - y1) + "\"/>";
            var markup = new StringBuilder("<").Append(prefix).Append(":grpSp><").Append(prefix).Append(":nvGrpSpPr>").Append(Named(group))
                .Append('<').Append(prefix).Append(":cNvGrpSpPr><a:grpSpLocks").Append(GroupLocks(group.Properties)).Append("/></").Append(prefix).Append(":cNvGrpSpPr></").Append(prefix)
                .Append(":nvGrpSpPr><").Append(prefix).Append(":grpSpPr").Append(Tone(group.Properties)).Append('>').Append(Transform(group, left, top, width, height, space))
                .Append("</").Append(prefix).Append(":grpSpPr>");
            foreach (var shape in group.Shapes!)
            {
                if (shape.Child is not { } child)
                    continue;
                double wide = Math.Max((double)child.Right - child.Left, 0), high = Math.Max((double)child.Bottom - child.Top, 0);
                markup.Append(stands?.Invoke(shape) == true ? Hidden(shape, Transform(shape, child.Left, child.Top, wide, high)) : Shape(shape, child.Left, child.Top, wide, high, true));
            }
            return markup.Append("</").Append(prefix).Append(":grpSp>").ToString();
        }

        // ------------------------------------------------------------------------------------------------------------
        // Pictures

        /// <summary>The place a picture is taken from where the file only names it or names it as well.</summary>
        static string? Linked(ArtProperties p) => ((p[0x106] ?? 0) & 0x08) != 0 ? p.Text(0x105) : null;

        /// <summary>Whether a shape tells anything about its line but whether there is one.</summary>
        static bool Drawn(ArtProperties p)
        {
            for (var id = 0x1C0; id < 0x1D8; id++)
            {
                if (p.Has(id))
                    return true;
            }
            return false;
        }

        string Picture(ArtShape shape, string place, double width, double height)
        {
            var p = shape.Properties;
            var markup = new StringBuilder("<").Append(prefix).Append(":pic");
            if (Macro(shape) is { Length: > 0 } macro)
                markup.Append(" macro=\"").Append(macro).Append('"');
            Published(markup, shape);
            // A picture in another form than the usual frame is filled and has a line, as a shape has.
            var framed = shape.Form is 75 or 1;
            markup.Append("><").Append(prefix).Append(":nvPicPr>").Append(Named(shape)).Append('<').Append(prefix).Append(":cNvPicPr").Append(framed ? "" : " preferRelativeResize=\"0\"")
                .Append("><a:picLocks").Append(PictureLocks(shape, framed)).Append("/></").Append(prefix).Append(":cNvPicPr></").Append(prefix).Append(":nvPicPr><").Append(prefix).Append(":blipFill><a:blip");
            if (Shown(shape) is { } picture)
                markup.Append(" r:embed=\"").Append(picture).Append('"');
            if (Linked(p) is { } link)
                markup.Append(" r:link=\"").Append(relate(OfficeRelationships + "/image", Target(link), true)).Append('"');
            markup.Append('>');
            if (p[0x107] is { } clear && clear != -1)
            {
                // The color that is seen through; its number in a palette is not looked up (measured).
                markup.Append("<a:clrChange><a:clrFrom>").Append(ColorMarkup(p, clear & 0xFFFFFF)).Append("</a:clrFrom><a:clrTo>").Append(ColorMarkup(p, clear & 0xFFFFFF, 0)).Append("</a:clrTo></a:clrChange>");
            }
            // Contrast and brightness go to full percents, in twos, halves toward zero (measured).
            double contrast = (p[0x108] ?? 65536) / 65536.0, bright = (p[0x109] ?? 0) / 32768.0;
            static int Percent(double value) => 2 * Math.Sign(value) * (int)Math.Ceiling(Math.Min(Math.Abs(value), 1) * 50 - 0.5);
            int bright2 = Percent(bright), contrast2 = Percent(contrast <= 1 ? contrast - 1 : 1 - 1 / contrast);
            if (bright2 != 0 || contrast2 != 0)
            {
                markup.Append("<a:lum");
                if (bright2 != 0)
                    markup.Append(" bright=\"").Append(bright2 * 1000).Append('"');
                if (contrast2 != 0)
                    markup.Append(" contrast=\"").Append(contrast2 * 1000).Append('"');
                markup.Append("/>");
            }
            if (p.Switch(0x13F, 2) == true)
                markup.Append("<a:grayscl/>");
            if (p.Switch(0x13F, 1) == true)
                markup.Append("<a:biLevel thresh=\"50000\"/>");
            markup.Append("<a:extLst><a:ext uri=\"{28A0092B-C50C-407E-A947-70E740481C1C}\"><a14:useLocalDpi val=\"0\"/></a:ext></a:extLst></a:blip><a:srcRect");
            Crop("l", 0x102);
            Crop("t", 0x100);
            Crop("r", 0x103);
            Crop("b", 0x101);
            markup.Append("/><a:stretch><a:fillRect/></a:stretch></").Append(prefix).Append(":blipFill>");
            var (form, round) = framed ? ("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>", false) : Form(shape, width, height);
            return markup.Append(Looks(shape, place, form, round, new Usual(!framed, !framed, Drawn(p)), prefix + ":spPr")).Append("</").Append(prefix).Append(":pic>").ToString();

            void Crop(string side, int id)
            {
                if (p[id] is { } part && part != 0)
                    markup.Append(' ').Append(side).Append("=\"").Append(Whole(part * 100000.0 / 65536)).Append('"');
            }
        }

        /// <summary>A place outside the workbook as a relationship names it: a path of the machine is a URL of a file.</summary>
        static string Target(string link) => link is [_, ':', ..] && char.IsAsciiLetter(link[0]) || link.StartsWith("\\\\", StringComparison.Ordinal) ? "file:///" + link : link;

        // ------------------------------------------------------------------------------------------------------------
        // What a shape is called and where it lies

        /// <summary>
        /// The box of a shape. A turned one is told as it lay before; in the file its box is that of the turned shape once it
        /// is nearer to lying across than upright (measured: from 45 degrees on, not from 135 on).
        /// </summary>
        static string Transform(ArtShape shape, double left, double top, double width, double height, string space = "")
        {
            var angle = (shape.Properties[0x004] ?? 0) / 65536.0;
            var markup = new StringBuilder("<a:xfrm");
            if (angle != 0)
            {
                // Mirrored once, a shape turns the other way.
                const double Round = 21600000;
                var turned = angle * 60000 % Round;
                markup.Append(" rot=\"").Append(Whole((shape.FlipHorizontal != shape.FlipVertical ? 2 * Round - turned : turned + Round) % Round)).Append('"');
            }
            if (shape.FlipHorizontal)
                markup.Append(" flipH=\"1\"");
            if (shape.FlipVertical)
                markup.Append(" flipV=\"1\"");
            var part = (angle % 180 + 180) % 180;
            if (part is >= 45 and < 135)
            {
                (left, top) = (left + width / 2 - height / 2, top + height / 2 - width / 2);
                (width, height) = (height, width);
            }
            return markup.Append("><a:off x=\"").Append(Whole(left)).Append("\" y=\"").Append(Whole(top)).Append("\"/><a:ext cx=\"").Append(Whole(width)).Append("\" cy=\"").Append(Whole(height))
                .Append("\"/>").Append(space).Append("</a:xfrm>").ToString();
        }

        /// <summary>The number, the name, the description and the link of a shape.</summary>
        /// <param name="stands">Whether the shape only stands for one of the older markup.</param>
        public string Named(ArtShape shape, bool stands = false)
        {
            var p = shape.Properties;
            var markup = new StringBuilder("<").Append(prefix).Append(":cNvPr id=\"").Append(shape.Id).Append("\" name=\"")
                .Append(XmlOut.Escape(NameOf(shape), attribute: true)).Append('"');
            if (p.Text(0x381) is { } description)
                markup.Append(" descr=\"").Append(XmlOut.Escape(Clean(description), attribute: true)).Append('"');
            if (stands)
            {
                return markup.Append(" hidden=\"1\"><a:extLst><a:ext uri=\"{63B3BB69-23CF-44E3-9099-C40C66FF867C}\"><a14:compatExt spid=\"_x0000_s").Append(shape.Id)
                    .Append("\"/></a:ext></a:extLst></").Append(prefix).Append(":cNvPr>").ToString();
            }
            if (p.Switch(0x3BF, 1) == true)
                markup.Append(" hidden=\"1\"");
            return p.Data(0x382) is { } link && Link(link) is { } click ? markup.Append('>').Append(click).Append("</").Append(prefix).Append(":cNvPr>").ToString() : markup.Append("/>").ToString();
        }

        /// <summary>The name of a shape, its own or the one Excel gives it.</summary>
        public static string NameOf(ArtShape shape) => Clean(shape.Properties.Text(0x380) ?? Name(shape));

        /// <summary>The name Excel gives a shape that has none: what it is and its number on the sheet.</summary>
        public static string Name(ArtShape shape)
        {
            var kind = shape.Shapes != null ? "Group" : shape.Form switch
            {
                0 => "Freeform",
                1 => "Rectangle",
                3 => "Oval",
                20 => "Line",
                202 => "Text Box",
                75 => (shape.Flags & 0x10) != 0 ? "Object" : "Picture",
                201 => shape.Object?.Kind switch
                {
                    XlsObject.Chart => "Chart",
                    XlsObject.Button => "Button",
                    XlsObject.CheckBox => "Check Box",
                    XlsObject.RadioButton => "Option Button",
                    XlsObject.Label => "Label",
                    XlsObject.Spinner => "Spinner",
                    XlsObject.ScrollBar => "Scroll Bar",
                    XlsObject.ListBox => "List Box",
                    XlsObject.GroupBox => "Group Box",
                    XlsObject.DropDown => "Drop Down",
                    XlsObject.EditBox => "Edit Box",
                    XlsObject.DialogBox => "Dialog Frame",
                    _ => "AutoShape",
                },
                _ => "AutoShape",
            };
            return kind + " " + (shape.Object?.Id ?? 0).ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>The link of a shape ([MS-ODRAW] 2.3.18.4): where a click on it leads.</summary>
        string? Link(byte[] data)
        {
            var link = new XlsHyperlink();
            try
            {
                Hyperlinks.Read(BiffRecord.Over(data), link);
            }
            catch (Exception e) when (e is InvalidDataException or ArgumentException)
            {
                return null;
            }
            var target = link.Target != null ? Target(link.Target) : null;
            if (target == null && link.Location == null)
                return null;
            var id = target != null ? relate(OfficeRelationships + "/hyperlink", link.Location != null ? target + "#" + link.Location : target, true)
                : relate(OfficeRelationships + "/hyperlink", "#" + link.Location, false);
            return "<a:hlinkClick r:id=\"" + id + "\"/>";
        }

        /// <summary>The macro that runs when the shape is clicked, as Excel names it in a package: "[0]!Name" for one of the workbook's own.</summary>
        public string Macro(ArtShape shape)
        {
            var part = shape.Object?.Part(0x04);
            if (Formula(part) is not { } name)
                return "";
            // A name the workbook tells stands alone; a macro's, which is none of them, says that it is of this workbook.
            return (part is { Length: > 6 } && (part[6] & 0x1F) == 0x03 || name.StartsWith('[') ? "" : "[0]!") + XmlOut.Escape(name, attribute: true);
        }

        /// <summary>The formula of an object ([MS-XLS] 2.5.187): the size of its tokens, four bytes nobody needs, the tokens.</summary>
        public string? Formula(ReadOnlySpan<byte> data)
        {
            var size = data.Length < 6 ? 0 : BinaryPrimitives.ReadUInt16LittleEndian(data) & 0x7FFF;
            return size == 0 || 6 + size > data.Length ? null : Formula(new XlsFormula(data.Slice(6, size).ToArray(), []));
        }

        /// <summary>The cell a shape's text comes from.</summary>
        string Cell(ArtShape shape) => shape.Text?.Formula is { } formula && Formula(formula) is { } cell ? XmlOut.Escape(cell, attribute: true) : "";

        string? Formula(XlsFormula formula)
        {
            if (owner.book.Version < XlsReader.Biff8)
                (formula.Sheets, formula.FirstName) = owner.book.Sheets[sheet].Drawing.Names;
            try
            {
                return owner.decoder.Text(formula, FormulaPlace.Cell, sheet, 0, 0);
            }
            catch (InvalidDataException)
            {
                return null;
            }
        }

        /// <summary>A shape that goes along when the sheet is published as a page.</summary>
        static void Published(StringBuilder markup, ArtShape shape)
        {
            if (shape.Object is { Flags: var flags } && (flags & 0x08) != 0)
                markup.Append(" fPublished=\"1\"");
        }

        // ------------------------------------------------------------------------------------------------------------
        // What must not be done with a shape

        static string Locks(ArtShape shape, bool words, bool line)
        {
            var p = shape.Properties;
            var markup = new StringBuilder();
            Moving(markup, p, shape.Form == 75);
            // Whether a shape may have arrowheads; where the file does not tell, lines and the open forms may (measured).
            if (p.Switch(0x1FF, 4) != true && !line && shape.Form is not (19 or (>= 41 and <= 52) or (>= 85 and <= 88) or (>= 178 and <= 181)))
                markup.Append(" noChangeArrowheads=\"1\"");
            if (line || words || p.Switch(0x33F, 3) == true)
                markup.Append(" noChangeShapeType=\"1\"");
            if (words || p.Switch(0x07F, 2) == true)
                markup.Append(" noTextEdit=\"1\"");
            return markup.ToString();
        }

        static string PictureLocks(ArtShape shape, bool framed)
        {
            var p = shape.Properties;
            var markup = new StringBuilder();
            Moving(markup, p, framed);
            if (p.Switch(0x1FF, 4) != true)
                markup.Append(" noChangeArrowheads=\"1\"");
            if (p.Switch(0x33F, 3) == true)
                markup.Append(" noChangeShapeType=\"1\"");
            if (p.Switch(0x07F, 4) == true)
                markup.Append(" noCrop=\"1\"");
            return markup.ToString();
        }

        static string GroupLocks(ArtProperties p)
        {
            var markup = new StringBuilder();
            void Lock(string name, int bit)
            {
                if (p.Switch(0x07F, bit) == true)
                    markup.Append(' ').Append(name).Append("=\"1\"");
            }
            Lock("noGrp", 0);
            Lock("noUngrp", 9);
            Lock("noSelect", 5);
            Lock("noRot", 8);
            Lock("noChangeAspect", 7);
            Lock("noMove", 6);
            Lock("noResize", 6);
            return markup.ToString();
        }

        static void Moving(StringBuilder markup, ArtProperties p, bool keepsAspect)
        {
            void Lock(string name, int bit, bool usual = false)
            {
                if (p.Switch(0x07F, bit) ?? usual)
                    markup.Append(' ').Append(name).Append("=\"1\"");
            }
            Lock("noGrp", 0);
            Lock("noSelect", 5);
            Lock("noRot", 8);
            Lock("noChangeAspect", 7, keepsAspect);
            Lock("noMove", 6);
            Lock("noResize", 6);
            Lock("noEditPoints", 3);
            Lock("noAdjustHandles", 1);
        }
    }
}
