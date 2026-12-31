using FreeSlate.Rendering;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Printing;

// Which cell or object of the workbook each piece of a page belongs to: what the tags of a PDF are made of (see SheetTags).
sealed partial class PagePainter
{
    SheetTags? Tags => job.Tags;

    protected override void Met(int from, int row, int column, bool beside)
    {
        if (Tags != null && items.Count > from)
            Tell(from, new TagKey(new SheetCell(sheet, row, column)) { Number = beside ? 1 : 0 });
    }

    protected override void Met(int from, SheetDrawings.Anchor anchor, double x, double y, double width, double height)
    {
        if (Tags != null && items.Count > from)
            Tell(from, Tags.Meet(anchor.Shape), (x * Css, y * Css, width * Css, height * Css));
    }

    /// <summary>A note drawn since.</summary>
    void MetNote(int from, object owner)
    {
        if (Tags != null && items.Count > from)
            Tell(from, Tags.Note(owner));
    }

    void Tell(int from, TagKey key, (double X, double Y, double Width, double Height)? area = null)
    {
        items.Insert(from, new TagItem(key) { Area = area });
        items.Add(TagItem.End);
    }
}
