using System.Buffers.Binary;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    /// <summary>
    /// The shapes of a part in the older markup; none for a part that cannot be read. Excel takes what is no markup, too:
    /// line breaks that nothing ends, as pages of HTML have them, and attributes said twice.
    /// </summary>
    List<VmlShape> OldShapes(string part)
    {
        if (!Exists(part))
            return [];
        if (Root(part) is { } root)
            return VmlShape.Read(root);
        var text = Encoding.UTF8.GetString(Bytes(part));
        try
        {
            return VmlShape.Read(XElement.Parse(Tag().Replace(UnclosedBreak().Replace(text, "<br/>"), Once)));
        }
        catch (System.Xml.XmlException)
        {
            return [];
        }

        // A tag with each of its attributes once, the first time it is said.
        static string Once(System.Text.RegularExpressions.Match tag)
        {
            var names = tag.Groups[1].Captures;
            if (names.Count == names.Select(n => n.Value).Distinct(StringComparer.Ordinal).Count())
                return tag.Value;
            var (said, result, at) = (new HashSet<string>(StringComparer.Ordinal), new StringBuilder(), tag.Index);
            for (var i = 0; i < names.Count; i++)
            {
                var value = tag.Groups[2].Captures[i];
                if (!said.Add(names[i].Value))
                {
                    result.Append(tag.Value.AsSpan(at - tag.Index, names[i].Index - at));
                    at = value.Index + value.Length;
                }
            }
            return result.Append(tag.Value.AsSpan(at - tag.Index)).ToString();
        }
    }

    [System.Text.RegularExpressions.GeneratedRegex(@"<[\w:]+(?:\s+([\w:.-]+)\s*=\s*(""[^""<]*""|'[^'<]*'))+\s*/?>", System.Text.RegularExpressions.RegexOptions.CultureInvariant)]
    private static partial System.Text.RegularExpressions.Regex Tag();

    [System.Text.RegularExpressions.GeneratedRegex(@"<br\s*>", System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant)]
    private static partial System.Text.RegularExpressions.Regex UnclosedBreak();

    // Notes and the buttons of filters.
    sealed partial class SheetArt
    {
        /// <summary>The most characters of a note and of its author's name.</summary>
        const int LongestNote = 32_767, LongestAuthor = 54;

        readonly record struct Note(int Row, int Column, bool Visible, int Object, string Author);

        readonly List<Note> notes = [];

        (string Part, List<VmlShape> Shapes)? read;

        /// <summary>The shapes of a part in the older markup, which notes and controls share.</summary>
        List<VmlShape> OldShapes(string old)
        {
            if (read is not { } known || known.Part != old)
                read = known = (old, owner.OldShapes(old));
            return known.Shapes;
        }

        /// <summary>The box a note has that says nothing of one: hidden, in the colors of the system's tips.</summary>
        static readonly XElement UsualBox = new("shape", new XAttribute("style", "visibility:hidden"), new XAttribute("fillcolor", "#ffffe1"), new XAttribute("insetmode", "auto"),
            new XElement("fill", new XAttribute("color2", "#ffffe1")), new XElement("shadow", new XAttribute("on", "t"), new XAttribute("color", "black"), new XAttribute("obscured", "t")),
            new XElement("path", new XAttribute("connecttype", "none")), new XElement("textbox", new XAttribute("style", "mso-direction-alt:auto")),
            new XElement("ClientData", new XAttribute("ObjectType", "Note"), new XElement("MoveWithCells"), new XElement("SizeWithCells"), new XElement("AutoFill", "False")));

        /// <summary>
        /// The notes of the sheet, whose boxes lie before all other objects, one behind the other as the file orders them. A
        /// thread of comments, which the format does not know and Excel leaves out, becomes a note with what was said.
        /// </summary>
        /// <param name="old">The part with the boxes; null for a sheet without one.</param>
        public void Notes(string? old)
        {
            if (sheet.Part == null || owner.Related(sheet.Part, "comments") is not { } list || owner.Root(list) is not { } root)
                return;
            var boxes = new Dictionary<CellRef, (VmlShape Shape, int Order)>();
            foreach (var shape in old == null ? [] : FreeSlate.Xlsx.Objects.LegacyDrawing.InOrder(OldShapes(old).Where(s => s.Kind == "Note"), s => s.Style("z-index")))
            {
                if (Index(shape.Fact("Row")) is { } row && Index(shape.Fact("Column")) is { } column)
                    boxes.TryAdd(new CellRef(row, column), (shape, boxes.Count));
            }
            var threads = CommentThreads.All(sheet).ToLookup(t => t.Cell, t => t.Id);
            var authors = Children(Child(root, "authors"), "author").Select(a => a.Value).ToList();
            var comments = Children(Child(root, "commentList"), "comment")
                .Select(c => (Comment: c, Place: CellRef.TryParse(BookWriter.Text(c, "ref"), out var cell) && cell.Row < Rows && cell.Column < Columns ? cell : default(CellRef?)))
                .Where(c => c.Place != null).DistinctBy(c => c.Place!.Value)
                .OrderBy(c => boxes.TryGetValue(c.Place!.Value, out var box) ? box.Order : int.MaxValue).ToList();
            foreach (var beyond in Children(Child(root, "commentList"), "comment"))
            {
                if (CellRef.TryParse(BookWriter.Text(beyond, "ref"), out var far) && (far.Row >= Rows || far.Column >= Columns))
                    owner.Lost(CompatibilityProblem.CellsBeyondSheet, CompatibilityLoss.Content, sheet, new RangeRef(far));
            }
            foreach (var (comment, place) in comments)
            {
                if (Full)
                    return;
                var cell = place!.Value;
                var author = Whole(comment, "authorId") is { } number && (uint)number < (uint)authors.Count ? authors[number] : "";
                var (text, fonts) = Words(Child(comment, "text"));
                if (threads[cell].FirstOrDefault() is { } thread && CommentThreads.Read(sheet, thread) is { Comments.Count: > 0 } said)
                {
                    owner.Lost(CompatibilityProblem.CommentThreads, CompatibilityLoss.Content, sheet, new RangeRef(cell));
                    (author, (text, fonts)) = (owner.book.Person(said.Comments[0].Author) ?? "", Said(said.Comments));
                }
                Write(cell, author, text, fonts, boxes.TryGetValue(cell, out var box) ? box.Shape : VmlShape.Of(UsualBox), old ?? "", Uid(comment, cell));
            }
        }

        static int? Index(string? text) =>
            int.TryParse(text, System.Globalization.NumberStyles.AllowLeadingSign | System.Globalization.NumberStyles.AllowLeadingWhite | System.Globalization.NumberStyles.AllowTrailingWhite,
                System.Globalization.CultureInfo.InvariantCulture, out var value) && value >= 0 ? value : null;

        /// <summary>What a note is told from others by: what the file has for it, else a number made of its place.</summary>
        Guid Uid(XElement comment, CellRef cell)
        {
            if (Guid.TryParse(BookWriter.Text(comment, "uid"), out var known))
                return known;
            var place = new byte[12];
            BinaryPrimitives.WriteInt32LittleEndian(place, index);
            BinaryPrimitives.WriteInt32LittleEndian(place.AsSpan(4), cell.Row);
            BinaryPrimitives.WriteInt32LittleEndian(place.AsSpan(8), cell.Column);
            return new Guid(ManagedCrypto.Md5(place));
        }

        /// <summary>The characters of a note and where each font begins; a part that names none has the workbook's own.</summary>
        (string Text, List<(int Start, int Font)> Fonts) Words(XElement? words)
        {
            var fonts = new List<(int Start, int Font)>();
            if (words == null)
                return ("", fonts);
            // Whoever says no color has the system's for text; whoever says nothing at all has the workbook's font.
            var usual = owner.book.Styles.Fonts is [var first, ..] ? first : new CellFont();
            using var reader = words.CreateReader();
            reader.MoveToContent();
            var item = RichText.Read(reader);
            var text = Cut(item.ToString() ?? "", LongestNote);
            if (item is not RichText rich)
                fonts.Add((0, owner.styles.Font(usual)));
            else
            {
                var at = 0;
                foreach (var run in rich.Runs(usual with { Color = null }, usual))
                {
                    if (at < text.Length && run.Text.Length > 0)
                        fonts.Add((at, owner.styles.Font(run.Font)));
                    at += run.Text.Length;
                }
            }
            return (text, fonts);
        }

        static string Cut(string text, int most) => text.Length <= most ? text : text[..(char.IsHighSurrogate(text[most - 1]) ? most - 1 : most)];

        /// <summary>A thread as the text of a note: each comment under the name of who wrote it, where names are kept.</summary>
        (string Text, List<(int Start, int Font)> Fonts) Said(IReadOnlyList<CellComment> comments)
        {
            var font = new CellFont { Name = "Segoe UI", Size = 9, Family = 2, Color = new StyleColor(ColorKind.Indexed, 81) };
            var (plain, bold) = (owner.styles.Font(font), owner.styles.Font(font with { Bold = true }));
            var text = new StringBuilder();
            var fonts = new List<(int, int)>();
            foreach (var comment in comments)
            {
                if (text.Length > 0)
                    text.Append('\n');
                var who = owner.book.Person(comment.Author) ?? "";
                if (text.Length + who.Length + comment.Text.Length + 3 > LongestNote)
                    break;
                fonts.Add((text.Length, bold));
                text.Append(who).Append(":\n");
                if (comment.Text.Length == 0)
                    continue;
                fonts.Add((text.Length, plain));
                text.Append(comment.Text.ReplaceLineEndings("\n"));
            }
            return (text.ToString(), fonts);
        }

        void Write(CellRef cell, string author, string text, List<(int Start, int Font)> fonts, VmlShape box, string old, Guid uid)
        {
            const int TextBox = 202, Kind = 0x19;
            var properties = new ShapeProperties();
            box.Set(properties, id => Named(old, id));
            if (NameOf(box) is { } name)
                properties.Text(Name, name);
            // A way of its own, as Excel writes one for an arc that was changed, goes before that of its form.
            if (box.Form == ArtPath.Arch && MovedArc().Match(box.Attribute("path") ?? "") is { Success: true } arc)
                Moved(properties, box, arc);
            else if (box.Attribute("path") is { Length: > 0 } && box.Size is { Width: > 0, Height: > 0 } size)
                ShapePath.Set(properties, GeometryDefinition.Parse(Docx.Vml.Geometry(box.Element, box.Type, "", size.Width / 12700, size.Height / 12700)), [], size.Width, size.Height, text: false);
            var id = NewShape(HereOf(box));
            properties.Set(0x80, id);
            var output = new BiffWriter();
            ShapeWords.Write(output, text, fonts, box.Alignment, box.Turned, null);
            var (across, down) = box.Flipped;
            var known = Known(Kind, box.Marks, o => o.U16(0x0D).U16(0x16).Bytes(uid.ToByteArray()).U16(0).U32(0x10));
            Add(id, box.Form is > 0 and var form ? form : TextBox, Typed | (across ? FlippedH : 0) | (down ? FlippedV : 0), properties, PlaceOf(box) ?? Beside(cell), known, output.ToArray());
            notes.Add(new Note(cell.Row, cell.Column, box.Is("Visible"), objects, Cut(author, LongestAuthor)));
        }

        [GeneratedRegex(@"^wr((?:-?\d*,){7}-?\d*)nfewr((?:-?\d*,){7}-?\d*)l(-?\d*,-?\d*)nsxe$")]
        private static partial Regex MovedArc();

        /// <summary>An arc whose ends were moved: the nine points its way names, and nothing of what they are, as Excel has it (<see cref="ArtPath.Moved"/>).</summary>
        static void Moved(ShapeProperties properties, VmlShape box, Match arc)
        {
            const int Right = 0x142, Bottom = 0x143, Kind = 0x144, Points = 0x145, Sites = 0x151, Complex = 4, Pair = 8;
            static int[] Numbers(string text) => [.. text.Split(',', ';').Select(n => int.TryParse(n, System.Globalization.NumberStyles.AllowLeadingSign, System.Globalization.CultureInfo.InvariantCulture, out var number) ? number : 0)];
            void List(int id, int[] numbers)
            {
                var list = new BiffWriter();
                foreach (var number in numbers)
                    list.I32(number);
                properties.List(id, numbers.Length / 2, Pair, list.Written);
            }
            if (Numbers(box.Attribute("coordsize") ?? "") is [var width, var height])
                properties.Set(Right, width).Set(Bottom, height);
            properties.Set(Kind, Complex);
            List(Points, Numbers(string.Join(',', arc.Groups[1].Value, arc.Groups[2].Value, arc.Groups[3].Value)));
            if (box.Child("path")?.Attributes().FirstOrDefault(a => a.Name.LocalName == "connectlocs")?.Value is { Length: > 0 } sites && Numbers(sites) is { } places && places.Length % 2 == 0)
                List(Sites, places);
        }

        /// <summary>The name of a shape of the older markup; null for one of those Excel makes of a shape's number.</summary>
        static string? NameOf(VmlShape shape)
        {
            const string Numbered = "_x0000_s";
            if (shape.Attribute("id") is not { Length: > 0 } id || id.StartsWith(Numbered, StringComparison.Ordinal) && Index(id[Numbered.Length..]) > 0)
                return null;
            var name = System.Xml.XmlConvert.DecodeName(id);
            return Cut(name.Contains('\0') ? id : name, 255);
        }

        /// <summary>The place of a shape of the older markup; null for one that does not say it.</summary>
        Spot? PlaceOf(VmlShape shape)
        {
            static long Emu(double pixels) => (long)Math.Round(Math.Max(0, pixels) * EmuPerPixel);
            if (shape.Cells is { } cells)
            {
                return SpotOf(new ShapePackage.Place(cells.Column, Emu(cells.ColumnOffset), cells.Row, Emu(cells.RowOffset), cells.ToColumn, Emu(cells.ToColumnOffset), cells.ToRow, Emu(cells.ToRowOffset)),
                    shape.Moving, beyond: true);
            }
            if (shape.Box is not { } box)
                return null;
            var (left, top) = ((long)Math.Max(0, box.Left), (long)Math.Max(0, box.Top));
            var ((column, columnOffset), (row, rowOffset)) = (Cell(0, left, Columns, Wide), Cell(0, top, Rows, High));
            var ((toColumn, toColumnOffset), (toRow, toRowOffset)) = (Cell(0, left + (long)box.Width, Columns, Wide), Cell(0, top + (long)box.Height, Rows, High));
            return SpotOf(new ShapePackage.Place(column, columnOffset, row, rowOffset, toColumn, toColumnOffset, toRow, toRowOffset), shape.Moving);
        }

        /// <summary>Where Excel puts the box of a new note: 15 pixels right of its cell and 10 above it, 128 wide and 86 high.</summary>
        Spot Beside(CellRef cell)
        {
            const long Pixel = (long)EmuPerPixel;
            var (column, row) = (Math.Min(cell.Column + 1, Columns - 1), Math.Max(cell.Row - 1, 0));
            var down = cell.Row == 0 ? 2 : Math.Max(0, (long)High(row) - 10);
            var (toColumn, toOffset) = Cell(column, (15 + 128) * Pixel, Columns, Wide);
            var (toRow, toRowOffset) = Cell(row, (down + 86) * Pixel, Rows, High);
            return SpotOf(new ShapePackage.Place(column, 15 * Pixel, row, down * Pixel, toColumn, toOffset, toRow, toRowOffset), 3);
        }

        /// <summary>
        /// The records of the notes, which stand behind the drawing in the order of their cells: the cell, whether its box is
        /// shown, the number of the box and who wrote it.
        /// </summary>
        public void NoteRecords(BiffWriter output)
        {
            foreach (var note in notes.OrderBy(n => n.Row).ThenBy(n => n.Column))
            {
                output.Begin(Rt.Note).U16(note.Row).U16(note.Column).U16(note.Visible ? 2 : 0).U16(note.Object).Text(note.Author).U8(0).End();
            }
        }

        // ------------------------------------------------------------------------------------------------------------
        // Filters

        /// <summary>The buttons of the sheet's filter: lists that drop down, of which the marks say whether their column is filtered.</summary>
        public void FilterButtons(IEnumerable<(CellRef Cell, bool Filtered)> buttons)
        {
            const int Kind = 0x14, Usual = 0x2101, Filters = 0x02, IsFiltered = 0x08;
            foreach (var (cell, filtered) in buttons)
            {
                if (cell.Row >= Rows || cell.Column >= Columns || Full)
                    continue;
                var id = NewShape();
                var properties = new ShapeProperties().Marks(Protection, 0x0104_0104).Marks(TextMarks, 0x0008_0008).Marks(0x1FF, 0x0008_0000).Marks(GroupMarks, 0x0002_0000);
                // How the list scrolls and what it holds, both empty: Excel fills it when it drops down.
                var known = Known(Kind, Usual, o => o
                    .U16(0x0C).U16(0x14).Zeros(8).U16(100).U16(1).U16(10).U16(0).U16(16).U16(1)
                    .U16(0x13).U16(0x1FEE).U16(0).U16(0).U16(4).U16(0x0301).U16(0).U16(Filters | (filtered ? IsFiltered : 0)).U16(8).Zeros(6), ends: false);
                Add(id, 201, Typed, properties, new Spot(false, 1, cell.Column, 0, cell.Row, 0, Math.Min(cell.Column + 1, Columns - 1), 0, Math.Min(cell.Row + 1, Rows - 1), 0), known);
            }
        }

        // ------------------------------------------------------------------------------------------------------------
        // Headers and footers

        /// <summary>
        /// The pictures of the sheet's headers and footers, known by the section they stand in (LH, CH, ... RF), of which only
        /// the size in pixels counts.
        /// </summary>
        /// <param name="old">The part that has them.</param>
        public void HeaderPictures(string old, BiffWriter output)
        {
            const ushort Size = 0xF010;
            const int Picture = 75;
            foreach (var shape in owner.OldShapes(old))
            {
                if (shape.Attribute("id") is not { Length: > 1 and <= 32 } name || shape.Size is not { } size)
                    continue;
                var properties = new ShapeProperties();
                shape.Set(properties, id => Named(old, id));
                if (!properties.Has(0x104))
                    continue;
                var id = NewShape();
                properties.Text(Name, name).Marks(ShapeMarks, 0x0010_0010);
                var at = Open(Shape);
                art.U16(Picture << 4 | 2).U16(ShapeFacts).I32(8).I32(id).I32(Placed | Typed);
                properties.Write(art);
                art.U16(0).U16(Size).I32(8).I32((int)Math.Round(size.Width / EmuPerPixel)).I32((int)Math.Round(size.Height / EmuPerPixel));
                Close(at);
            }
            if (number != 0)
                HeaderPicture(output, group: false, Finish());
        }

        /// <summary>The number of a picture in the drawing's store by the name a part's relationship has for it; 0 for none.</summary>
        int Named(string part, string id) =>
            owner.book.Package.Relationship(part, id) is { External: false } relationship && owner.Exists(relationship.Target) ? store.Pictures.Add(owner.Bytes(relationship.Target)) : 0;
    }
}
