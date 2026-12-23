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
        List<ArtShape> Shapes => allShapes ??= sheet.Drawing.Shapes();

        /// <summary>Writes the drawing of the sheet: its pictures, charts and shapes, each at its place.</summary>
        /// <returns>The relationship of the drawing's part, or null where there is nothing to draw.</returns>
        string? DrawingPart()
        {
            if (Shapes.Count == 0)
                return null;
            var relationships = new Relationships();
            var shapes = new ShapeMarkup(owner, index, "xdr", relationships.Add);
            var anchors = new StringBuilder();
            foreach (var shape in Shapes)
            {
                var role = RoleOf(shape);
                if (role is Role.Note or Role.None or Role.Chart)
                    continue;
                if (role is Role.Control or Role.Embedded)
                {
                    if (shape.Anchor is { } place)
                        anchors.Append("<mc:AlternateContent><mc:Choice Requires=\"a14\">").Append(Anchored(place, shape, shapes.Hidden(shape))).Append("</mc:Choice><mc:Fallback/></mc:AlternateContent>");
                    continue;
                }
                if (shapes.KeptAnchor(shape) is { } kept)
                    anchors.Append(kept);
                else if (shape.Anchor is { } anchor)
                {
                    var (x, y, width, height) = Box(anchor);
                    anchors.Append(Anchored(anchor, shape, shapes.Shape(shape, x, y, width, height)));
                }
            }
            if (anchors.Length == 0)
                return null;
            var name = "drawing" + (++owner.drawings).ToString(CultureInfo.InvariantCulture) + ".xml";
            owner.Entry("xl/drawings/" + name, XmlOut.Declaration + "<xdr:wsDr" + DrawingNamespaces + ">" + anchors + "</xdr:wsDr>");
            owner.Override("/xl/drawings/" + name, "application/vnd.openxmlformats-officedocument.drawing+xml");
            if (relationships.Part is { } part)
                owner.Entry("xl/drawings/_rels/" + name + ".rels", part);
            return Relationship(OfficeRelationships + "/drawing", "../drawings/" + name);
        }

        const int Pixel = 9525;

        /// <summary>
        /// The box of a shape in EMU: from corner to corner, each as far into its cell as the file tells but not beyond it.
        /// One whose corners are the wrong way round has no width or height (measured).
        /// </summary>
        (double X, double Y, double Width, double Height) Box(ArtAnchor anchor)
        {
            double X(int column, int part) => (ColumnLeft(column) + Math.Min(Into(part, 1024, ColumnWide(column)), ColumnWide(column))) * (double)Pixel;
            double Y(int row, int part)
            {
                var (top, height) = RowPlace(row);
                return (top + Math.Min(Into(part, 256, height), height)) * (double)Pixel;
            }
            double x = X(anchor.Column1, anchor.Dx1), y = Y(anchor.Row1, anchor.Dy1);
            return (x, y, Math.Max(X(anchor.Column2, anchor.Dx2) - x, 0), Math.Max(Y(anchor.Row2, anchor.Dy2) - y, 0));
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
