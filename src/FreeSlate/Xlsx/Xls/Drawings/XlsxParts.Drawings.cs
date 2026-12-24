using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    int drawings;

    const string DrawingNamespaces = " xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\""
        + " xmlns:r=\"" + OfficeRelationships + "\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\"";

    /// <summary>The relationships of a part, written as they are asked for.</summary>
    sealed class Relationships
    {
        readonly StringBuilder markup = new();
        int count;

        public string Add(string type, string target, bool external)
        {
            var id = "rId" + (++count).ToString(CultureInfo.InvariantCulture);
            markup.Append("<Relationship Id=\"").Append(id).Append("\" Type=\"").Append(XmlOut.Escape(type, attribute: true)).Append("\" Target=\"")
                .Append(XmlOut.Escape(target, attribute: true)).Append(external ? "\" TargetMode=\"External\"/>" : "\"/>");
            return id;
        }

        /// <summary>The part, or null where nothing was asked for.</summary>
        public string? Part => count == 0 ? null : XmlOut.Declaration + "<Relationships xmlns=\"" + PackageRelationships + "\">" + markup + "</Relationships>";
    }

    sealed partial class XlsxSheet
    {
        List<ArtShape>? allShapes;

        /// <summary>The shapes of the sheet, from the hindmost to the foremost.</summary>
        List<ArtShape> Shapes => allShapes ??= sheet.Drawing.Own is { } own ? Measured(own) : sheet.Drawing.Shapes();

        /// <summary>
        /// The shapes of an older sheet, whose groups have no coordinates of their own: Excel gives them some of 20,000 parts for the columns
        /// from the second to the one after the last, and so for the rows; one to a pixel where a group lies within one (measured).
        /// Pictures reach a pixel further than their corner tells, and a group reaches as far as its shapes (measured).
        /// </summary>
        List<ArtShape> Measured(List<ArtShape> shapes)
        {
            foreach (var group in shapes)
            {
                Further(group);
                if (group is not { Shapes: not null, Anchor: { } a })
                    continue;
                double left = Across(a.Column1 + 1, 0), right = Across(a.Column2 + 1, 0), top = Down(a.Row1 + 1, 0), bottom = Down(a.Row2 + 1, 0);
                double wide = right > left ? 20000 / (right - left) : 1.0 / Pixel, high = bottom > top ? 20000 / (bottom - top) : 1.0 / Pixel;
                (int, int, int, int) Place(ArtAnchor b)
                {
                    static int Whole(double value) => (int)Math.Round(value, MidpointRounding.AwayFromZero);
                    var (x, y, width, height) = Box(b);
                    return (Whole((x - left) * wide), Whole((y - top) * high), Whole((x + width - left) * wide), Whole((y + height - top) * high));
                }
                void Inside(ArtShape outer)
                {
                    outer.Space = Place(outer.Anchor!.Value);
                    foreach (var shape in outer.Shapes!)
                    {
                        shape.Child = Place(shape.Anchor!.Value);
                        if (shape.Shapes != null)
                            Inside(shape);
                    }
                }
                Inside(group);
            }
            return shapes;
        }

        /// <summary>Writes the drawing of the sheet: its pictures, charts and shapes, each at its place.</summary>
        /// <returns>The relationship of the drawing's part, or null where there is nothing to draw.</returns>
        string? DrawingPart()
        {
            if (Shapes.Count == 0)
                return null;
            var relationships = new Relationships();
            var shapes = new ShapeMarkup(owner, index, "xdr", relationships.Add, shape => RoleOf(shape) == Role.ActiveX);
            var anchors = new StringBuilder();
            foreach (var shape in Shapes)
            {
                var role = RoleOf(shape);
                if (role is Role.Note or Role.None)
                    continue;
                if (role == Role.Chart)
                {
                    if (shape.Anchor is { } corners && owner.ChartPart(shape.Object!.ChartRecords!, index) is { } chart)
                        anchors.Append(Anchored(corners, shape, ChartFrame(shapes.Named(shape), relationships.Add(OfficeRelationships + "/chart", "../charts/" + chart, false))));
                    continue;
                }
                if (role is Role.Control or Role.Embedded or Role.ActiveX)
                {
                    if (shape.Anchor is { } place && !sheet.Dialog)
                        anchors.Append("<mc:AlternateContent><mc:Choice Requires=\"a14\">").Append(Anchored(place, shape, shapes.Hidden(shape))).Append("</mc:Choice><mc:Fallback/></mc:AlternateContent>");
                    continue;
                }
                if (shape.Anchor is { } around && HoldsActive(shape))
                {
                    var (x, y, width, height) = Box(around);
                    anchors.Append("<mc:AlternateContent><mc:Choice Requires=\"a14\">").Append(Anchored(around, shape, shapes.Shape(shape, x, y, width, height))).Append("</mc:Choice><mc:Fallback/></mc:AlternateContent>");
                }
                else if (shapes.KeptAnchor(shape) is { } kept)
                    anchors.Append(kept);
                else if (shape.Anchor is { } anchor)
                {
                    var (x, y, width, height) = Box(anchor);
                    anchors.Append(Anchored(anchor, shape, shapes.Shape(shape, x, y, width, height)));
                }
            }
            if (anchors.Length == 0)
                return null;
            return DrawingPart(anchors.ToString(), relationships);
        }

        /// <summary>Writes the part of a drawing.</summary>
        /// <returns>The sheet's relationship to it.</returns>
        string DrawingPart(string anchors, Relationships relationships)
        {
            var name = "drawing" + (++owner.drawings).ToString(CultureInfo.InvariantCulture) + ".xml";
            owner.Entry("xl/drawings/" + name, XmlOut.Declaration + "<xdr:wsDr" + DrawingNamespaces + ">" + anchors + "</xdr:wsDr>");
            owner.Override("/xl/drawings/" + name, "application/vnd.openxmlformats-officedocument.drawing+xml");
            if (relationships.Part is { } part)
                owner.Entry("xl/drawings/_rels/" + name + ".rels", part);
            return Relationship(OfficeRelationships + "/drawing", "../drawings/" + name);
        }

        const int Pixel = 9525;

        void Further(ArtShape shape)
        {
            if (shape is { Object.Kind: XlsObject.Picture, Anchor: { } a })
            {
                // The place after a pixel, in the next column or row where the cell ends with it.
                static (int Cell, int Part) Next(int cell, int part, int whole, int size) =>
                    size <= 0 ? (cell, part) : Into(part, whole, size) + 1 is var pixel && pixel < size ? (cell, Into(pixel, size, whole)) : (cell + 1, 0);
                var (column, dx) = Next(a.Column2, a.Dx2, 1024, ColumnWide(a.Column2));
                var (row, dy) = Next(a.Row2, a.Dy2, 256, RowPlace(a.Row2).Height);
                shape.Anchor = a with { Column2 = column, Dx2 = dx, Row2 = row, Dy2 = dy };
            }
            ArtAnchor? all = null;
            foreach (var inner in shape.Shapes ?? [])
            {
                Further(inner);
                var b = inner.Anchor!.Value;
                var o = all ?? b;
                var (column1, dx1) = First((o.Column1, o.Dx1), (b.Column1, b.Dx1));
                var (row1, dy1) = First((o.Row1, o.Dy1), (b.Row1, b.Dy1));
                var (column2, dx2) = Last((o.Column2, o.Dx2), (b.Column2, b.Dx2));
                var (row2, dy2) = Last((o.Row2, o.Dy2), (b.Row2, b.Dy2));
                all = new ArtAnchor(shape.Anchor!.Value.Flags, column1, dx1, row1, dy1, column2, dx2, row2, dy2);
            }
            shape.Anchor = all ?? shape.Anchor;

            static (int, int) First((int, int) a, (int, int) b) => a.CompareTo(b) <= 0 ? a : b;
            static (int, int) Last((int, int) a, (int, int) b) => a.CompareTo(b) >= 0 ? a : b;
        }

        /// <summary>
        /// The box of a shape in EMU: from corner to corner, each as far into its cell as the file tells but not beyond it.
        /// One whose corners are the wrong way round has no width or height (measured).
        /// </summary>
        (double X, double Y, double Width, double Height) Box(ArtAnchor anchor)
        {
            double x = Across(anchor.Column1, anchor.Dx1), y = Down(anchor.Row1, anchor.Dy1);
            return (x, y, Math.Max(Across(anchor.Column2, anchor.Dx2) - x, 0), Math.Max(Down(anchor.Row2, anchor.Dy2) - y, 0));
        }

        double Across(int column, int part) => (ColumnLeft(column) + Math.Min(Into(part, 1024, ColumnWide(column)), ColumnWide(column))) * (double)Pixel;

        double Down(int row, int part)
        {
            var (top, height) = RowPlace(row);
            return (top + Math.Min(Into(part, 256, height), height)) * (double)Pixel;
        }

        static int Into(int part, int whole, int size) => (int)Math.Round((double)part * size / whole, MidpointRounding.AwayFromZero);

        /// <summary>A shape's markup in the frame that ties it to cells.</summary>
        string Anchored(ArtAnchor anchor, ArtShape shape, string markup)
        {
            var result = new StringBuilder("<xdr:twoCellAnchor").Append(anchor.Flags switch { 2 => " editAs=\"oneCell\"", 3 => " editAs=\"absolute\"", _ => "" }).Append('>');
            var (column1, dx1, column2, dx2) = (anchor.Column1, anchor.Dx1, anchor.Column2, anchor.Dx2);
            if (column1 > column2 || column1 == column2 && dx1 > dx2)
                (column1, dx1, column2, dx2) = (column2, dx2, column1, dx1);
            var (row1, dy1, row2, dy2) = (anchor.Row1, anchor.Dy1, anchor.Row2, anchor.Dy2);
            if (row1 > row2 || row1 == row2 && dy1 > dy2)
                (row1, dy1, row2, dy2) = (row2, dy2, row1, dy1);
            void Corner(string name, int column, int dx, int row, int dy) =>
                result.Append("<xdr:").Append(name).Append("><xdr:col>").Append(column).Append("</xdr:col><xdr:colOff>").Append((long)Into(dx, 1024, ColumnWide(column)) * Pixel)
                    .Append("</xdr:colOff><xdr:row>").Append(row).Append("</xdr:row><xdr:rowOff>").Append((long)Into(dy, 256, RowPlace(row).Height) * Pixel).Append("</xdr:rowOff></xdr:").Append(name).Append('>');
            Corner("from", column1, dx1, row1, dy1);
            Corner("to", column2, dx2, row2, dy2);
            result.Append(markup).Append("<xdr:clientData");
            // Whether it may be changed while the sheet is protected, and whether it is printed.
            if (shape.Object is { Locked: false })
                result.Append(" fLocksWithSheet=\"0\"");
            if (shape.Object is { Printed: false })
                result.Append(" fPrintsWithSheet=\"0\"");
            return result.Append("/></xdr:twoCellAnchor>").ToString();
        }
    }
}
