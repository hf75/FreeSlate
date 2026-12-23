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
            /// <summary>What Excel makes anew itself (the buttons of filters), or a frame with nothing in it.</summary>
            None,
        }

        Role RoleOf(ArtShape shape)
        {
            var o = shape.Object;
            if (o?.Kind == XlsObject.Note)
                return Role.Note;
            if (shape.Form == 201)
            {
                return o switch
                {
                    { Kind: XlsObject.Chart, ChartRecords: not null } => Role.Chart,
                    { ForExcel: false, Kind: XlsObject.Button or (>= XlsObject.CheckBox and <= XlsObject.DropDown) } => Role.Control,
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
            void Add(ArtShape shape, ArtAnchor anchor, string kind, bool hidden, string more)
            {
                var (x, y, width, height) = Box(anchor);
                order++;
                oldForms.Add(shape.Form);
                oldNumbers.Add(shape.Id >> 10);
                oldShapes.Append(shapes.Old(shape, (x / Pixel, y / Pixel, width / Pixel, height / Pixel), order, hidden, ClientData(shape, anchor, kind, more)));
            }
            foreach (var shape in Shapes)
            {
                if (shape.Anchor is not { } anchor)
                    continue;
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
                }
            }
            // Notes without a box in the drawing get one where Excel puts that of a new note.
            var spare = ((oldNumbers.Count > 0 ? oldNumbers.Max : index) + 1) << 10;
            foreach (var note in sheet.Notes)
            {
                if (!note.Own && !(notes.TryGetValue(note.ObjectId, out var left) && left == note))
                    continue;
                int row = Math.Min(note.Row, 65535), column = Math.Min(note.Column, 255);
                var anchor = new ArtAnchor(3, Math.Min(column + 1, 252), 0, Math.Max(row - 1, 0), 0, Math.Min(column + 1, 252) + 2, 0, Math.Max(row - 1, 0) + 4, 0);
                var shape = new ArtShape { Form = 202, Id = ++spare };
                foreach (var (id, value) in (ReadOnlySpan<(int, int)>)[(0x08B, 2), (0x0BF, 0x80008), (0x181, 0x8000050), (0x183, 0x8000050), (0x201, 0), (0x23F, 0x30003)])
                    shape.Properties.Put(id, value);
                Add(shape, anchor, "Note", !note.Shown, "<x:AutoFill>False</x:AutoFill>" + NoteData(note));
            }
            if (oldShapes.Length == 0)
                return null;

            var markup = new StringBuilder("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">")
                .Append("<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"").AppendJoin(',', oldNumbers).Append("\"/></o:shapelayout>");
            OldForms(markup, oldForms);
            markup.Append(oldShapes).Append("</xml>");
            return OldPart(markup.ToString(), relationships);
        }

        /// <summary>The forms the shapes of an older drawing name: what they have unless they say otherwise.</summary>
        static void OldForms(StringBuilder markup, HashSet<int> forms)
        {
            foreach (var form in forms.Order())
            {
                markup.Append("<v:shapetype id=\"_x0000_t").Append(form).Append("\" coordsize=\"21600,21600\" o:spt=\"").Append(form).Append("\" path=\"m,l,21600r21600,l21600,xe\"")
                    .Append(form == 75 ? " o:preferrelative=\"t\" filled=\"f\" stroked=\"f\"" : "").Append("><v:stroke joinstyle=\"miter\"/>").Append(form switch
                    {
                        201 => "<v:path shadowok=\"f\" o:extrusionok=\"f\" strokeok=\"f\" fillok=\"f\" o:connecttype=\"rect\"/><o:lock v:ext=\"edit\" shapetype=\"t\"/>",
                        75 => "<v:path o:extrusionok=\"f\" gradientshapeok=\"t\" o:connecttype=\"rect\"/><o:lock v:ext=\"edit\" aspectratio=\"t\"/>",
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
