using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    int activeParts;

    sealed partial class XlsxSheet
    {
        /// <summary>An ActiveX control: a picture object that says where the properties of the control are kept.</summary>
        /// <param name="ClassId">The class Windows knows it by.</param>
        /// <param name="Bytes">Its properties: a stream that begins with the class, or a compound file.</param>
        /// <param name="InStorage">Whether they are a compound file.</param>
        /// <param name="License">The key a control may ask for before it is made; empty for none.</param>
        /// <param name="Cell">The formula of the cell it is linked with, as the object has it; empty for none.</param>
        /// <param name="Entries">The formula of the cells its entries come from.</param>
        /// <param name="Flags">What the object says of its picture.</param>
        sealed record ActiveControl(Guid ClassId, byte[] Bytes, bool InStorage, string License, byte[] Cell, byte[] Entries, int Flags);

        readonly Dictionary<ArtShape, ActiveControl?> actives = [];

        /// <summary>The control a picture stands for; null for a picture alone, and where its properties are missing or damaged.</summary>
        ActiveControl? Active(ArtShape shape)
        {
            if (shape.Object is not { Kind: XlsObject.Picture } o)
                return null;
            if (!actives.TryGetValue(shape, out var found))
            {
                try
                {
                    found = Active(o);
                }
                catch (InvalidDataException)
                {
                    // Its storage is damaged: the picture stays.
                }
                actives[shape] = found;
            }
            return found;
        }

        /// <summary>
        /// The control of an object ([MS-XLS] 2.5.150 FtPictFmla, 2.5.202 and 2.5.203): a formula with a token that stands for the
        /// object and the name of its class; the place of its properties in the stream of all controls, or the number of a storage;
        /// a key; the cell it is linked with and those its entries come from. The files of the collections have each control of
        /// Microsoft Forms in the stream, as the bytes a newer file has in the part activeX1.bin.
        /// </summary>
        ActiveControl? Active(XlsObject o)
        {
            const int IsControl = 0x10, InStream = 0x20;
            var flags = o.Part(0x08) is { Length: >= 2 } own ? BinaryPrimitives.ReadUInt16LittleEndian(own) : 0;
            if ((flags & IsControl) == 0 || o.Part(0x09) is not { } part)
                return null;
            var at = 0;
            Formula();
            var place = Number();
            byte[]? bytes;
            Guid type;
            if ((flags & InStream) != 0)
            {
                var size = Number();
                if (place < 0 || size < 16 || owner.book.Stream?.Invoke("Ctls") is not { } all || place > all.Length || size > all.Length - place)
                    return null;
                bytes = all.AsSpan(place, size).ToArray();
                type = new Guid(bytes.AsSpan(0, 16));
            }
            else
            {
                if (owner.book.Storage?.Invoke("MBD" + place.ToString("X8", CultureInfo.InvariantCulture)) is not { } storage)
                    return null;
                (bytes, type) = (storage.As(Opc.CompoundStorage.RootName).ToArray(), storage.ClassId);
            }
            var key = Number();
            var license = "";
            if (key > 0 && key <= part.Length - at)
            {
                license = Encoding.Unicode.GetString(part, at, key & ~1).TrimEnd('\0');
                at += key;
            }
            return new ActiveControl(type, bytes, (flags & InStream) == 0, license, Formula(), Formula(), flags);

            int Number()
            {
                if (at > part.Length - 4)
                    return 0;
                at += 4;
                return BinaryPrimitives.ReadInt32LittleEndian(part.AsSpan(at - 4));
            }
            byte[] Formula()
            {
                if (at > part.Length - 2)
                    return [];
                int size = BinaryPrimitives.ReadUInt16LittleEndian(part.AsSpan(at)), from = at + 2;
                at = Math.Min(part.Length, from + size);
                return part[from..at];
            }
        }

        /// <summary>Whether a group holds ActiveX controls, or a group in it does.</summary>
        bool HoldsActive(ArtShape shape) => shape.Shapes?.Exists(s => RoleOf(s) == Role.ActiveX || HoldsActive(s)) == true;

        /// <summary>
        /// The shapes that stand on the sheet itself, each with its place, and in the place of a group the ActiveX controls it holds:
        /// the sheet's list and the older drawing have those as if they stood on the sheet (measured with a group Excel saved).
        /// </summary>
        IEnumerable<(ArtShape Shape, ArtAnchor Anchor)> Standing()
        {
            foreach (var shape in Shapes)
            {
                if (shape.Anchor is not { } anchor)
                    continue;
                yield return (shape, anchor);
                if (HoldsActive(shape))
                {
                    foreach (var held in Inside(shape, Box(anchor), anchor.Flags))
                        yield return held;
                }
            }
        }

        IEnumerable<(ArtShape Shape, ArtAnchor Anchor)> Inside(ArtShape group, (double X, double Y, double Width, double Height) box, int flags)
        {
            var (left, top, right, bottom) = group.Space;
            double across = right > left ? box.Width / ((double)right - left) : 0, down = bottom > top ? box.Height / ((double)bottom - top) : 0;
            foreach (var shape in group.Shapes!)
            {
                if (shape.Child is not { } child)
                    continue;
                var place = (X: box.X + ((double)child.Left - left) * across, Y: box.Y + ((double)child.Top - top) * down,
                    Width: Math.Max(((double)child.Right - child.Left) * across, 0), Height: Math.Max(((double)child.Bottom - child.Top) * down, 0));
                if (RoleOf(shape) == Role.ActiveX)
                {
                    var ((column1, dx1), (column2, dx2)) = (ColumnAt(place.X), ColumnAt(place.X + place.Width));
                    var ((row1, dy1), (row2, dy2)) = (RowAt(place.Y), RowAt(place.Y + place.Height));
                    yield return (shape, new ArtAnchor(flags, column1, dx1, row1, dy1, column2, dx2, row2, dy2));
                }
                else if (shape.Shapes != null)
                {
                    foreach (var held in Inside(shape, place, flags))
                        yield return held;
                }
            }
        }

        (int Cell, int Part) ColumnAt(double place) => CellAt(place, 256, 1024, column => (ColumnLeft(column), ColumnWide(column)));

        (int Cell, int Part) RowAt(double place) => CellAt(place, 65536, 256, RowPlace);

        /// <summary>The column or row a place in EMU lies in, and how far into it as the part of it an anchor tells.</summary>
        static (int Cell, int Part) CellAt(double place, int cells, int whole, Func<int, (long Start, int Size)> of)
        {
            var pixel = (long)Math.Round(Math.Clamp(place / Pixel, 0, int.MaxValue));
            var (first, last) = (0, cells - 1);
            while (first < last)
            {
                var middle = (first + last + 1) / 2;
                (first, last) = of(middle).Start <= pixel ? (middle, last) : (first, middle - 1);
            }
            var (start, size) = of(first);
            return (first, size <= 0 ? 0 : Into((int)Math.Min(pixel - start, size), size, whole));
        }

        /// <summary>What the older drawing says of a control alone.</summary>
        static string ActiveData(ActiveControl control, string? cell, string? entries)
        {
            static string Told(string element, string? formula) => formula == null ? "" : $"<x:{element}>{XmlOut.Escape(formula, attribute: false)}</x:{element}>";
            return Told("FmlaLink", cell) + Told("FmlaRange", entries) + "<x:CF>Pict</x:CF>" + ((control.Flags & 1) != 0 ? "<x:AutoPict/>" : "") + "<x:MapOCX/>";
        }

        /// <summary>
        /// The ActiveX controls of the sheet, each with a part that names its class and one with its properties, as Excel 16 writes
        /// those of a newer file (measured with the controls of four): the entries of the sheet's list.
        /// </summary>
        string ActiveControls()
        {
            var markup = new StringBuilder();
            ShapeMarkup? shapes = null;
            foreach (var (shape, anchor) in Standing())
            {
                if (RoleOf(shape) != Role.ActiveX || Active(shape) is not { } control)
                    continue;
                shapes ??= new ShapeMarkup(owner, index, "xdr", Relationship);
                var name = "activeX" + (++owner.activeParts).ToString(CultureInfo.InvariantCulture);
                owner.Entry($"xl/activeX/{name}.bin", control.Bytes);
                owner.Override($"/xl/activeX/{name}.bin", "application/vnd.ms-office.activeX");
                var binary = new Relationships();
                var held = binary.Add("http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary", name + ".bin", false);
                owner.Entry($"xl/activeX/_rels/{name}.xml.rels", binary.Part!);
                owner.Entry($"xl/activeX/{name}.xml", XmlOut.Declaration + $"<ax:ocx ax:classid=\"{control.ClassId.ToString("B").ToUpperInvariant()}\""
                    + (control.License.Length > 0 ? $" ax:license=\"{XmlOut.Escape(ShapeMarkup.Clean(control.License), attribute: true)}\"" : "")
                    + $" ax:persistence=\"{(control.InStorage ? "persistStorage" : "persistStreamInit")}\" r:id=\"{held}\" xmlns:ax=\"http://schemas.microsoft.com/office/2006/activeX\" xmlns:r=\"{OfficeRelationships}\"/>");
                owner.Override($"/xl/activeX/{name}.xml", "application/vnd.ms-office.activeX+xml");
                var id = Relationship(OfficeRelationships + "/control", $"../activeX/{name}.xml");
                var head = $"<control shapeId=\"{shape.Id.ToString(CultureInfo.InvariantCulture)}\" r:id=\"{id}\" name=\"{XmlOut.Escape(ShapeMarkup.NameOf(shape), attribute: true)}\"";
                var macro = shapes.Macro(shape);
                static string Told(string attribute, string? formula) => formula == null ? "" : $" {attribute}=\"{XmlOut.Escape(formula, attribute: true)}\"";
                markup.Append("<mc:AlternateContent><mc:Choice Requires=\"x14\">").Append(head).Append("><controlPr").Append(ObjectFlags(shape.Object!))
                    .Append((control.Flags & 1) == 0 ? " autoPict=\"0\"" : "").Append(macro.Length > 0 ? $" macro=\"{macro}\"" : "").Append(Described(shape))
                    .Append(Told("linkedCell", shapes.Formula(control.Cell))).Append(Told("listFillRange", shapes.Formula(control.Entries)));
                if (shapes.Shown(shape) is { } picture)
                    markup.Append(" r:id=\"").Append(picture).Append('"');
                markup.Append('>').Append(Placed(anchor)).Append("</controlPr></control></mc:Choice><mc:Fallback>").Append(head).Append("/></mc:Fallback></mc:AlternateContent>");
            }
            return markup.ToString();
        }

        /// <summary>A control's name as the id of its shape in the older drawing.</summary>
        static string ActiveName(ArtShape shape) => XmlConvert.EncodeLocalName(ShapeMarkup.NameOf(shape))!;
    }
}
