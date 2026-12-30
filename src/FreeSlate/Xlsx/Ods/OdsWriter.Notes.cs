using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Odf;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Ods;

// Notes of cells: the box of each with its place on the sheet and its look, and the letters of its text.
sealed partial class OdsWriter
{
    /// <summary>What says where a note's box lies from its cell and how large it is: where that is as before, the box has gone with its cell.</summary>
    public static readonly XName NotePlace = Docx.Wml.Own + "at";

    /// <summary>Writes a note, or a thread of comments, which has no box and no letters of its own.</summary>
    void Annotation(Worksheet sheet, CellNote note, Special at)
    {
        line.Start("office:annotation").Attr("office:display", note.Visible ? "true" : null);
        if (at.Box is { } box)
        {
            // Both programs measure the place from the sheet's corner (measured).
            var cells = Measured(sheet);
            var (left, top) = cells.Place((box.Anchor.Column, box.Anchor.ColumnOffset, box.Anchor.Row, box.Anchor.RowOffset));
            var (right, bottom) = cells.Place((box.Anchor.ToColumn, box.Anchor.ToColumnOffset, box.Anchor.ToRow, box.Anchor.ToRowOffset));
            static string Length(long emu) => Points(emu / OdfUnits.EmuPerPoint);
            line.Attr("draw:style-name", Boxed(box)).Attr("svg:width", Length(right - left)).Attr("svg:height", Length(bottom - top)).Attr("svg:x", Length(left)).Attr("svg:y", Length(top));
            if (told != null)
            {
                var (x, y) = cells.Place((note.Cell.Column, 0, note.Cell.Row, 0));
                line.Attr("fs:at", $"{Length(left - x)} {Length(top - y)} {Length(right - left)} {Length(bottom - top)}");
            }
        }
        if (book.Person(note.Author) is { Length: > 0 } author)
            line.Start("dc:creator").Text(Clean(author)).End();
        // Of a note nobody knows when it was written: to LibreOffice it is one of the day it is opened, whatever word stands there (measured).
        if (at.Written is { } day)
            line.Start("dc:date").Text(day.ToString("yyyy-MM-ddTHH:mm:ss", System.Globalization.CultureInfo.InvariantCulture)).End();
        if (at.Comment is { } comment)
            Lettered(SheetNotes.Letters(comment, book.Styles.DefaultFont), at.Box is { } aligned ? Aligned(aligned.Horizontal) : null);
        else
            Paragraphs(line, note.Text);
        line.End();
    }

    /// <summary>The style of a note's box. All of it is said, for a note that says nothing has a ground, a line and a shadow of LibreOffice's own there (measured).</summary>
    string Boxed(SheetNotes.Box box)
    {
        var look = box.Look;
        var graphic = new XElement(OdfNs.Style + "graphic-properties",
            new OdfPaintWriter(output).Line(look.Line is { } color ? new Drawing.Outline(look.Weight * OdfUnits.EmuPerPoint, new SolidFill(color), look.Dash ?? "solid", "flat", "miter", 8, "sng") : null, ends: false));
        void Say(XName name, string value) => graphic.Add(new XAttribute(name, value));
        Say(Drawn("fill"), look.Fill != null ? "solid" : "none");
        if (look.Fill is { } ground)
            Say(Drawn("fill-color"), ground.ToHex());
        if (look.Fill != null && look.Opacity < 0.9995)
            Say(Drawn("opacity"), OdfUnits.PercentText(look.Opacity));
        Say(Drawn("shadow"), look.Shadow != null ? "visible" : "hidden");
        if (look.Shadow is { } shade)
        {
            Say(Drawn("shadow-offset-x"), Points(look.Across));
            Say(Drawn("shadow-offset-y"), Points(look.Down));
            Say(Drawn("shadow-color"), shade.ToHex());
        }
        // LibreOffice draws the line to the cell, and its head, in its own way (measured with 26.8).
        Say(Drawn("caption-escape-direction"), "auto");
        Say(Drawn("auto-grow-width"), "false");
        Say(Drawn("auto-grow-height"), "false");
        Say(Drawn("textarea-vertical-align"), box.Vertical switch { VerticalAlignment.Center => "middle", VerticalAlignment.Bottom => "bottom", VerticalAlignment.Justify or VerticalAlignment.Distributed => "justify", _ => "top" });
        if (look.Inset is var (left, top, right, bottom))
        {
            foreach (var (side, points) in new[] { ("left", left), ("top", top), ("right", right), ("bottom", bottom) })
                Say(OdfNs.Fo + ("padding-" + side), Points(points));
        }
        return output.Styles.Style("graphic", new XAttribute(OdfNs.Style + "parent-style-name", Behind(look.Shadow != null)), graphic);
    }

    /// <summary>
    /// The common style a note's box is built on: LibreOffice takes from there alone whether a box has a shadow, whatever its own style says (measured with 26.8). That of the notes is as it is in
    /// files that LibreOffice writes; the other is this one without a shadow.
    /// </summary>
    string Behind(bool shadow)
    {
        const string Notes = "Note", Plain = "Note_20_without_20_shadow";
        if (!noted)
        {
            noted = true;
            XAttribute Has(XName name, string value) => new(name, value);
            var arrow = output.Define("marker", "Note arrow", whole: true, Has(OdfNs.Svg + "viewBox", "0 0 2 3"), Has(OdfNs.Svg + "d", "M1 0L0 3L2 3Z"));
            output.Common.Add(new XElement(OdfNs.Style + "style", Has(OdfNs.Style + "name", Notes), Has(OdfNs.Style + "family", "graphic"),
                new XElement(OdfNs.Style + "graphic-properties", Has(Drawn("stroke"), "solid"), Has(Drawn("marker-start"), arrow), Has(Drawn("marker-start-width"), "2mm"), Has(Drawn("marker-start-center"), "false"),
                    Has(Drawn("fill"), "solid"), Has(Drawn("fill-color"), "#ffffc0"), Has(Drawn("auto-grow-height"), "true"), Has(Drawn("auto-grow-width"), "false"),
                    new[] { "left", "top", "right", "bottom" }.Select(side => Has(OdfNs.Fo + ("padding-" + side), "1mm")),
                    Has(Drawn("shadow"), "visible"), Has(Drawn("shadow-offset-x"), "1mm"), Has(Drawn("shadow-offset-y"), "1mm"), Has(Drawn("shadow-color"), "#000000"))));
            output.Common.Add(new XElement(OdfNs.Style + "style", Has(OdfNs.Style + "name", Plain), Has(OdfNs.Style + "display-name", "Note without shadow"), Has(OdfNs.Style + "family", "graphic"),
                Has(OdfNs.Style + "parent-style-name", Notes), new XElement(OdfNs.Style + "graphic-properties", Has(Drawn("shadow"), "hidden"))));
        }
        return shadow ? Notes : Plain;
    }

    bool noted;

    /// <summary>The style of the paragraphs of a note whose lines do not begin at the left; its box saying so is not enough for LibreOffice (measured).</summary>
    string? Aligned(HorizontalAlignment across) =>
        across switch { HorizontalAlignment.Center => "center", HorizontalAlignment.Right => "end", HorizontalAlignment.Justify or HorizontalAlignment.Distributed => "justify", _ => null } is { } said
            ? output.Styles.Style("paragraph", new XElement(OdfNs.Style + "paragraph-properties", new XAttribute(OdfNs.Fo + "text-align", said))) : null;

    /// <summary>Writes a note's text, each piece with all its letters look like, as Excel does: they have nothing of the cell's.</summary>
    void Lettered(List<RichTextRun> runs, string? paragraph)
    {
        line.Start("text:p").Attr("text:style-name", paragraph);
        for (var i = 0; i < runs.Count; i++)
        {
            var (text, font) = runs[i];
            var style = styles.TextStyle(styles.Properties(font));
            var lines = text.ReplaceLineEndings("\n").Split('\n');
            for (var n = 0; n < lines.Length; n++)
            {
                if (n > 0)
                    line.End().Start("text:p").Attr("text:style-name", paragraph);
                if (lines[n].Length == 0)
                    continue;
                line.Start("text:span").Attr("text:style-name", style);
                Characters(line, lines[n], n > 0 || i == 0 || runs[i - 1].Text is [.., ' ' or '\n' or '\r'], n < lines.Length - 1 || i == runs.Count - 1 || runs[i + 1].Text is ['\n' or '\r', ..]);
                line.End();
            }
        }
        line.End();
    }
}
