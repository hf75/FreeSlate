using System.Xml.Linq;
using FreeSlate.Metafiles;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // The objects of a sheet.
    sealed partial class SheetRecords
    {
        XElement? kept;

        /// <summary>
        /// A part of a sheet that is no grid of cells, a dialog or a chart, as its file has it: nothing of it is taken apart
        /// when the workbook is read. Null for other sheets.
        /// </summary>
        XElement? Kept(string name)
        {
            if (sheet.HasCells || sheet.Part == null)
                return null;
            kept ??= owner.Root(sheet.Part) ?? new XElement(name);
            return Child(kept, name) ?? Newer(kept, name);
        }

        /// <summary>An element that stands in an alternative for versions since 2010.</summary>
        static XElement? Newer(XElement element, string name) => element.DescendantsAndSelf(MarkupCompatibility.Mc + "Choice").SelectMany(c => c.Elements()).FirstOrDefault(e => e.Name.LocalName == name);

        /// <summary>A list of the sheet's objects, which Excel puts into an alternative for versions since 2010.</summary>
        XElement? ObjectList(string name)
        {
            if (Section(name) is { } list)
                return list;
            foreach (var section in sheet.Sections)
            {
                if (section.Name.Length == 0 && section.Markup?.Contains("<" + name, StringComparison.Ordinal) == true && SheetMarkup.Parse(section.Markup) is { } kept && Newer(kept, name) is { } newer)
                    return newer;
            }
            return null;
        }

        /// <summary>The part a section of the sheet names by its relationship; null for none.</summary>
        string? PartOf(string section) =>
            sheet.Part is { } part && RelationshipId(Section(section)) is { } id && owner.book.Package.Relationship(part, id) is { External: false } relationship && owner.Exists(relationship.Target)
                ? relationship.Target : null;

        partial void Drawings()
        {
            var art = new SheetArt(owner, sheet, index, owner.art);
            var old = PartOf("legacyDrawing");
            art.Old(old, ObjectList("controls"), ObjectList("oleObjects"));
            art.Notes(old);
            art.FilterButtons(FilterButtons());
            art.Objects();
            art.Controls();
            art.Write(Output);
            if (PartOf("legacyDrawingHF") is { } pictures)
                new SheetArt(owner, sheet, index, owner.headerArt).HeaderPictures(pictures, Output);
            art.NoteRecords(Output);
        }

        /// <summary>
        /// The picture behind the cells ([MS-XLS] 2.4.19 BkHim), which the format holds as nothing but a bitmap of three
        /// bytes for each pixel, from the bottom row up. Excel puts white behind what one lets through.
        /// </summary>
        partial void Background()
        {
            const int Bitmap = 9, Head = 12, Most = 65_535;
            if (PartOf("picture") is not { } part || PicturePixels.Decode(owner.Bytes(part)) is not var (width, height, rgba) || width > Most || height > Most)
                return;
            var line = (width * 3 + 3) & ~3;
            if ((long)line * height > 256 << 20)
                return;
            Output.Begin(Rt.BkHim).U16(Bitmap).U16(1).I32(Head + line * height).I32(Head).U16(width).U16(height).U16(1).U16(24);
            var row = new byte[line];
            for (var y = height - 1; y >= 0; y--)
            {
                for (var x = 0; x < width; x++)
                {
                    var pixel = rgba.AsSpan((y * width + x) * 4, 4);
                    for (var c = 0; c < 3; c++)
                        row[x * 3 + c] = (byte)((pixel[2 - c] * pixel[3] + 255 * (255 - pixel[3]) + 127) / 255);
                }
                Output.Bytes(row);
            }
            Output.End();
        }
    }
}
