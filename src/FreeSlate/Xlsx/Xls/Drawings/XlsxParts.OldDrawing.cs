using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    int oldDrawings;

    sealed partial class XlsxSheet
    {
        /// <summary>What a shape of a sheet is, which decides where it is written.</summary>
        enum Role
        {
            /// <summary>A shape or a picture.</summary>
            Drawn,
            Chart,
            /// <summary>The box of a note.</summary>
            Note,
            /// <summary>A control of a form: a button, a check box, a list.</summary>
            Control,
            /// <summary>An object of another program, kept in the file with a picture of it.</summary>
            Embedded,
            /// <summary>An ActiveX control, kept in the file with a picture of it.</summary>
            ActiveX,
            /// <summary>What Excel makes anew itself (the buttons of filters), or a frame with nothing in it.</summary>
            None,
        }

        Role RoleOf(ArtShape shape)
        {
            var o = shape.Object;
            if (o?.Kind == XlsObject.Note)
                return Role.Note;
            if (Active(shape) != null)
                return Role.ActiveX;
            if (shape.Form == 201)
            {
                return o switch
                {
                    { Kind: XlsObject.Chart, ChartRecords: not null } => Role.Chart,
                    { ForExcel: false, Kind: XlsObject.Button or (>= XlsObject.CheckBox and <= XlsObject.DropDown) } => Role.Control,
                    // An ActiveX control the file has no properties of, or damaged ones: its picture is all there is.
                    { Kind: XlsObject.Picture } when shape.Properties[0x104] is not (null or 0) || shape.Picture != null => Role.Drawn,
                    _ => Role.None,
                };
            }
            return o?.Kind == XlsObject.Picture && Embedded(shape) != null ? Role.Embedded : Role.Drawn;
        }

        readonly StringBuilder oldShapes = new();
        readonly HashSet<int> oldForms = [];
        readonly SortedSet<int> oldNumbers = [];

        /// <summary>
        /// Writes the drawing in the older markup: the boxes of notes, which stand nowhere else, and once more the controls
        /// and the embedded objects.
        /// </summary>
        /// <returns>The relationship of its part, or null where the sheet needs none.</returns>
        string? OldDrawing()
        {
            var relationships = new Relationships();
            var shapes = new ShapeMarkup(owner, index, "xdr", relationships.Add);
            var notes = new Dictionary<int, XlsNote>();
            foreach (var note in sheet.Notes)
            {
                if (!note.Own)
                    notes.TryAdd(note.ObjectId, note);
            }
            var order = 0;
            void Add(ArtShape shape, ArtAnchor anchor, string kind, bool hidden, string more, string? name = null)
            {
                var (x, y, width, height) = Box(anchor);
                order++;
                oldForms.Add(shape.Form);
                oldNumbers.Add(shape.Id >> 10);
                oldShapes.Append(shapes.Old(shape, (x / Pixel, y / Pixel, width / Pixel, height / Pixel), order, hidden, ClientData(shape, anchor, kind, more), name));
            }
            foreach (var (shape, anchor) in Standing())
            {
                switch (RoleOf(shape))
                {
                    case Role.Note when notes.Remove(shape.Object!.Id, out var note):
                        Add(shape, anchor, "Note", !note.Shown, NoteData(note));
                        break;
                    case Role.Control when Control(shape, shapes) is { } control:
                        Add(shape, anchor, control.OldKind, false, control.Data);
                        break;
                    case Role.Embedded when Embedded(shape) is { } embedded:
                        Add(shape, anchor, "Pict", false, embedded.Data);
                        break;
                    case Role.ActiveX when Active(shape) is { } active:
                        Add(shape, anchor, "Pict", shape.Properties.Switch(0x3BF, 1) == true, ActiveData(active, shapes.Formula(active.Cell), shapes.Formula(active.Entries)), ActiveName(shape));
                        break;
                }
            }
            // Notes without a box in the drawing get one where Excel puts that of a new note.
            var spare = ((oldNumbers.Count > 0 ? oldNumbers.Max : index) + 1) << 10;
            // Those of older files, whose notes never have one, count on from the sheet's other shapes (measured).
            if (sheet.Drawing.Number >= 0)
            {
                static int Greatest(IEnumerable<ArtShape> shapes) => shapes.Select(s => s.Shapes != null ? Math.Max(s.Id, Greatest(s.Shapes)) : s.Id).DefaultIfEmpty().Max();
                spare = Math.Max(Greatest(Shapes), (sheet.Drawing.Number + 1) << 10);
            }
            foreach (var note in sheet.Notes)
            {
                if (!note.Own && !(notes.TryGetValue(note.ObjectId, out var left) && left == note))
                    continue;
                var anchor = NoteAnchor(Math.Min(note.Row, 65535), Math.Min(note.Column, 255));
                var shape = new ArtShape { Form = 202, Id = ++spare };
                foreach (var (id, value) in (ReadOnlySpan<(int, int)>)[(0x08B, 2), (0x0BF, 0x80008), (0x181, 0x8000050), (0x183, 0x8000050), (0x1C0, 0x8000051), (0x201, 0x8000051), (0x23F, 0x10001)])
                    shape.Properties.Put(id, value);
                Add(shape, anchor, "Note", !note.Shown, "<x:Locked>False</x:Locked><x:AutoFill>False</x:AutoFill><x:LockText>False</x:LockText>" + NoteData(note));
            }
            if (oldShapes.Length == 0)
                return null;

            var markup = new StringBuilder("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">")
                .Append("<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"").AppendJoin(',', oldNumbers).Append("\"/></o:shapelayout>");
            OldForms(markup, oldForms);
            markup.Append(oldShapes).Append("</xml>");
            return OldPart(markup.ToString(), relationships);
        }

        /// <summary>
        /// Where Excel puts the box of a note that has none, 128 pixels by 86: it begins 15 pixels into the next column that is shown, and
        /// 10 above its cell's row; 2 below the top of the sheet for the first row (measured with 219 notes).
        /// </summary>
        ArtAnchor NoteAnchor(int row, int column)
        {
            column = Math.Min(column + 1, 252);
            while (column < 252 && ColumnWide(column) == 0)
                column++;
            var top = row == 0 ? 2 : Math.Max(RowPlace(row).Top - 10, 0);
            var (column1, dx1) = AcrossAt(ColumnLeft(column) + 15, column);
            var (column2, dx2) = AcrossAt(ColumnLeft(column) + 143, column);
            var (row1, dy1) = DownAt(top, Math.Max(row - 1, 0));
            var (row2, dy2) = DownAt(top + 86, row);
            return new ArtAnchor(3, column1, dx1, row1, dy1, column2, dx2, row2, dy2);

            (int, int) AcrossAt(long x, int from)
            {
                while (from < 255 && ColumnLeft(from) + ColumnWide(from) <= x)
                    from++;
                var wide = ColumnWide(from);
                return (from, wide > 0 ? Into((int)Math.Clamp(x - ColumnLeft(from), 0, wide), wide, 1024) : 0);
            }
            (int, int) DownAt(long y, int from)
            {
                while (from > 0 && RowPlace(from).Top > y)
                    from--;
                // Hidden rows are passed over, but not the whole of a sheet of them.
                for (var last = Math.Min(from + 1000, 65535); from < last && RowPlace(from) is var place && place.Top + place.Height <= y;)
                    from++;
                var (top, height) = RowPlace(from);
                return (from, height > 0 ? Into((int)Math.Clamp(y - top, 0, height), height, 256) : 0);
            }
        }

        /// <summary>
        /// How the frame of a picture runs: half the width of its line outside the picture, after the example in ECMA-376 Part 4,
        /// 14.6.1. With the path of a plain rectangle Excel counts the form itself among the sheet's shapes (measured: three
        /// where there are two).
        /// </summary>
        static readonly string pictureFrame = string.Concat(new[]
        {
            "if lineDrawn pixelLineWidth 0", "sum @0 1 0", "sum 0 0 @1", "prod @2 1 2", "prod @3 21600 pixelWidth", "prod @3 21600 pixelHeight",
            "sum @0 0 1", "prod @6 1 2", "prod @7 21600 pixelWidth", "sum @8 21600 0", "prod @7 21600 pixelHeight", "sum @10 21600 0",
        }.Select(f => "<v:f eqn=\"" + f + "\"/>"));

        /// <summary>The forms the shapes of an older drawing name: what they have unless they say otherwise.</summary>
        static void OldForms(StringBuilder markup, HashSet<int> forms)
        {
            foreach (var form in forms.Order())
            {
                if (form is not ShapeForms.TextBox && Objects.LegacyKinds.OfForm(form) is { } kind)
                {
                    markup.Append(Objects.LegacyKinds.Type(kind));
                    continue;
                }
                markup.Append("<v:shapetype id=\"_x0000_t").Append(form).Append("\" coordsize=\"21600,21600\" o:spt=\"").Append(form).Append("\" path=\"")
                    .Append(form == 75 ? "m@4@5l@4@11@9@11@9@5xe\" o:preferrelative=\"t\" filled=\"f\" stroked=\"f\"" : "m,l,21600r21600,l21600,xe\"").Append("><v:stroke joinstyle=\"miter\"/>").Append(form switch
                    {
                        201 => "<v:path shadowok=\"f\" o:extrusionok=\"f\" strokeok=\"f\" fillok=\"f\" o:connecttype=\"rect\"/><o:lock v:ext=\"edit\" shapetype=\"t\"/>",
                        75 => "<v:formulas>" + pictureFrame + "</v:formulas><v:path o:extrusionok=\"f\" gradientshapeok=\"t\" o:connecttype=\"rect\"/><o:lock v:ext=\"edit\" aspectratio=\"t\"/>",
                        _ => "<v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>",
                    }).Append("</v:shapetype>");
            }
        }

        string OldPart(string markup, Relationships related)
        {
            var name = "vmlDrawing" + (++owner.oldDrawings).ToString(CultureInfo.InvariantCulture) + ".vml";
            owner.Entry("xl/drawings/" + name, markup);
            if (related.Part is { } part)
                owner.Entry("xl/drawings/_rels/" + name + ".rels", part);
            return Relationship(OfficeRelationships + "/vmlDrawing", "../drawings/" + name);
        }

        static string NoteData(XlsNote note)
        {
            int row = Math.Min(note.Row, 65535), column = Math.Min(note.Column, 255);
            return "<x:Row>" + row.ToString(CultureInfo.InvariantCulture) + "</x:Row><x:Column>" + column.ToString(CultureInfo.InvariantCulture) + "</x:Column>"
                   + (note.RowHidden ? "<x:RowHidden/>" : "") + (note.ColumnHidden ? "<x:ColHidden/>" : "") + (note.Shown ? "<x:Visible/>" : "");
        }

        /// <summary>
        /// What a shape of the older drawing is to Excel. The corners are told in pixels; an element says that it does not
        /// move or does not change its size with the cells.
        /// </summary>
        string ClientData(ArtShape shape, ArtAnchor anchor, string kind, string more)
        {
            var markup = new StringBuilder("<x:ClientData ObjectType=\"").Append(kind).Append("\">");
            if ((anchor.Flags & 1) != 0)
                markup.Append("<x:MoveWithCells/>");
            if ((anchor.Flags & 2) != 0)
                markup.Append("<x:SizeWithCells/>");
            markup.Append("<x:Anchor>").Append(anchor.Column1).Append(", ").Append(Into(anchor.Dx1, 1024, ColumnWide(anchor.Column1)))
                .Append(", ").Append(anchor.Row1).Append(", ").Append(Into(anchor.Dy1, 256, RowPlace(anchor.Row1).Height))
                .Append(", ").Append(anchor.Column2).Append(", ").Append(Into(anchor.Dx2, 1024, ColumnWide(anchor.Column2)))
                .Append(", ").Append(anchor.Row2).Append(", ").Append(Into(anchor.Dy2, 256, RowPlace(anchor.Row2).Height)).Append("</x:Anchor>");
            if (shape.Object is { } o)
            {
                if (!o.Locked)
                    markup.Append("<x:Locked>False</x:Locked>");
                if (!o.Printed)
                    markup.Append("<x:PrintObject>False</x:PrintObject>");
                if (!o.AutomaticFill)
                    markup.Append("<x:AutoFill>False</x:AutoFill>");
                if (!o.AutomaticLine)
                    markup.Append("<x:AutoLine>False</x:AutoLine>");
            }
            if (kind != "Note" && MacroOf(shape) is { Length: > 0 } macro)
                markup.Append("<x:FmlaMacro>").Append(macro).Append("</x:FmlaMacro>");
            if (shape.Text is { } text)
            {
                var (across, along) = (text.Horizontal switch { 2 => "Center", 3 => "Right", 4 => "Justify", 7 => "Distributed", _ => "" }, text.Vertical switch { 2 => "Center", 3 => "Bottom", 4 => "Justify", 7 => "Distributed", _ => "" });
                if (across.Length > 0)
                    markup.Append("<x:TextHAlign>").Append(across).Append("</x:TextHAlign>");
                if (along.Length > 0)
                    markup.Append("<x:TextVAlign>").Append(along).Append("</x:TextVAlign>");
                if (!text.Locked)
                    markup.Append("<x:LockText>False</x:LockText>");
            }
            return markup.Append(more).Append("</x:ClientData>").ToString();
        }

        string MacroOf(ArtShape shape) => new ShapeMarkup(owner, index, "xdr", (_, _, _) => "").Macro(shape);

        /// <summary>The names controls and embedded objects use in the sheet's own part.</summary>
        const string ObjectNamespaces = " xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\""
            + " xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"";

        /// <summary>The place of a control or an embedded object in the sheet's own part, tied to its cells as the shape is.</summary>
        string Placed(ArtAnchor anchor)
        {
            var markup = new StringBuilder("<anchor").Append((anchor.Flags & 1) == 0 ? " moveWithCells=\"1\"" : "").Append((anchor.Flags & 2) == 0 ? " sizeWithCells=\"1\"" : "").Append('>');
            Corner("from", anchor.Column1, anchor.Dx1, anchor.Row1, anchor.Dy1);
            Corner("to", anchor.Column2, anchor.Dx2, anchor.Row2, anchor.Dy2);
            return markup.Append("</anchor>").ToString();

            void Corner(string name, int column, int dx, int row, int dy) =>
                markup.Append('<').Append(name).Append("><xdr:col>").Append(column).Append("</xdr:col><xdr:colOff>").Append((long)Into(dx, 1024, ColumnWide(column)) * Pixel)
                    .Append("</xdr:colOff><xdr:row>").Append(row).Append("</xdr:row><xdr:rowOff>").Append((long)Into(dy, 256, RowPlace(row).Height) * Pixel).Append("</xdr:rowOff></").Append(name).Append('>');
        }

        /// <summary>What the sheet's own part says of every control and object alike: whether it is protected and printed, whether Excel chooses its look.</summary>
        static string ObjectFlags(XlsObject o) => (o.Locked ? "" : " locked=\"0\"") + " defaultSize=\"0\"" + (o.Printed ? "" : " print=\"0\"")
            + (o.AutomaticFill ? "" : " autoFill=\"0\"") + (o.AutomaticLine ? "" : " autoLine=\"0\"");

        /// <summary>The text that stands for a control or an object.</summary>
        static string Described(ArtShape shape) => shape.Properties.Text(0x381) is { } text ? " altText=\"" + XmlOut.Escape(ShapeMarkup.Clean(text), attribute: true) + "\"" : "";
    }
}
