using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Ods;

// Annotations of cells as the notes of a workbook: the comments part with their authors and texts, and the shapes of
// their boxes in a drawing of the older kind (VML), as Excel writes them.
sealed partial class OdsReader
{
    int noteParts;

    /// <summary>Writes a sheet's notes and gives the relationships of its comments and its drawing.</summary>
    (string Comments, string Drawing) Notes(int sheet, List<(int Row, int Column, OdsCell Cell)> notes, ColumnInfo columns, SheetLayout layout,
        List<(string Id, string Type, string Target, bool External)> relationships)
    {
        var number = ++noteParts;
        var authors = new List<string>();
        var comments = new StringBuilder();
        var shapes = new StringBuilder();
        var shapeId = 1024 * number;
        foreach (var (row, column, cell) in notes)
        {
            var annotation = cell.Annotation!;
            var author = annotation.Element(OdsNs.XDc + "creator")?.Value ?? "";
            var authorId = authors.IndexOf(author);
            if (authorId < 0)
            {
                authors.Add(author);
                authorId = authors.Count - 1;
            }
            var text = string.Join("\n", annotation.Elements(OdsNs.XText + "p").Select(p => Paragraph(p)));
            if (text.Length > MaxText)
                text = text[..MaxText];
            var reference = CellRef.ColumnName(column) + (row + 1).ToString(CultureInfo.InvariantCulture);
            comments.Append("<comment ref=\"").Append(reference).Append("\" authorId=\"").Append(authorId.ToString(CultureInfo.InvariantCulture)).Append("\"><text>")
                .Append(XlsxStrings.Text(text)).Append("</text></comment>");
            var shown = (string?)annotation.Attribute(OdsNs.XOffice + "display") == "true";
            var anchor = Anchor(row, column);
            shapes.Append("<v:shape id=\"_x0000_s").Append((++shapeId).ToString(CultureInfo.InvariantCulture))
                .Append("\" type=\"#_x0000_t202\" style='position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:")
                .Append((shapeId - 1024 * number).ToString(CultureInfo.InvariantCulture)).Append(";visibility:").Append(shown ? "visible" : "hidden")
                .Append("' fillcolor=\"#ffffe1\" o:insetmode=\"auto\"><v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/>")
                .Append("<v:path o:connecttype=\"none\"/><v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox>")
                .Append("<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>").Append(anchor).Append("</x:Anchor><x:AutoFill>False</x:AutoFill>")
                .Append("<x:Row>").Append(row.ToString(CultureInfo.InvariantCulture)).Append("</x:Row><x:Column>").Append(column.ToString(CultureInfo.InvariantCulture)).Append("</x:Column>");
            if (shown)
                shapes.Append("<x:Visible/>");
            shapes.Append("</x:ClientData></v:shape>");
        }
        var part = new StringBuilder(XmlOut.Declaration).Append($"<comments xmlns=\"{Main}\"><authors>");
        foreach (var author in authors)
            part.Append("<author>").Append(XlsxStrings.Escape(author)).Append("</author>");
        part.Append("</authors><commentList>").Append(comments).Append("</commentList></comments>");
        var commentsName = $"xl/comments{number}.xml";
        parts.Add((commentsName, Encoding.UTF8.GetBytes(part.ToString())));
        overrides.Add(("/" + commentsName, "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"));
        var drawing = new StringBuilder("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">")
            .Append("<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"").Append(number.ToString(CultureInfo.InvariantCulture)).Append("\"/></o:shapelayout>")
            .Append("<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/>")
            .Append("<v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>").Append(shapes).Append("</xml>");
        var drawingName = $"xl/drawings/vmlDrawing{number}.vml";
        parts.Add((drawingName, Encoding.UTF8.GetBytes(drawing.ToString())));
        var drawingId = "rId" + (relationships.Count + 1).ToString(CultureInfo.InvariantCulture);
        relationships.Add((drawingId, RelationshipsNs + "/vmlDrawing", $"../drawings/vmlDrawing{number}.vml", false));
        var commentsId = "rId" + (relationships.Count + 1).ToString(CultureInfo.InvariantCulture);
        relationships.Add((commentsId, RelationshipsNs + "/comments", $"../comments{number}.xml", false));
        _ = sheet;
        _ = columns;
        _ = layout;
        return (commentsId, drawingId);
    }

    /// <summary>The text of a paragraph of an annotation, white space collapsed as in cells.</summary>
    static string Paragraph(XElement paragraph)
    {
        using var reader = paragraph.CreateReader();
        reader.MoveToContent();
        return OdsText.Paragraph(reader).Text;
    }

    /// <summary>Where Excel puts a new note's box: right of its cell, from a row above it, four rows high.</summary>
    static string Anchor(int row, int column)
    {
        var top = Math.Max(row - 1, 0);
        var topOffset = row == 0 ? 2 : 10;
        var bottom = top + 4;
        var bottomOffset = row == 0 ? 4 : 16;
        return string.Join(", ", new[] { column + 1, 15, top, topOffset, column + 3, 15, bottom, bottomOffset }.Select(v => v.ToString(CultureInfo.InvariantCulture)));
    }
}
