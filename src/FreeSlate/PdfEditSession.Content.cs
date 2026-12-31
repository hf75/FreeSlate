using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfEditSession
{
    /// <summary>Replace a text wherever it stands on the pages, regardless of line breaks. Letters that stay the same keep their look.
    /// The others get the one of the first letter they replace, with the font of the page itself as far as that has them, otherwise
    /// with one of the same family or kind. The paragraph gets new lines where it is necessary, and what stands below it in the same column moves.
    /// If there is no room for more lines, the letters of the paragraph become smaller.
    /// <para>Text that is only there to be found, like the one below a scanned page, stays, and so do comments, fields and
    /// bookmarks.</para></summary>
    /// <param name="text">What is looked for. Spaces and line breaks count as one space.</param>
    /// <param name="replacement">What comes in its place. It can be empty, and it can have several lines.</param>
    /// <param name="pages">The pages to look at, all of them without a list.</param>
    /// <param name="wrap">Whether lines are broken anew where it is necessary. Otherwise only what follows in the same line moves,
    /// and the line gets as long as its text needs.</param>
    /// <returns>How many places there were.</returns>
    public int ReplaceText(string text,string replacement,bool matchCase = false,IReadOnlyList<int>? pages = null,bool wrap = true)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        ArgumentNullException.ThrowIfNull(replacement);
        string wanted = Collapsed(text), trimmed = Bare(wanted);
        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        // The letters of words that are read from right to left can stand in the page the other way around.
        bool turned = trimmed.Any(TextEdit.Backwards);
        return ReplaceText(pages,wrap,page => turned || Bare(page).Contains(trimmed,comparison),said =>
        {
            var edits = new List<TextEdit>();
            for (int at = 0; (at = said.IndexOf(wanted,at,comparison)) >= 0; at += wanted.Length) edits.Add(new(at,wanted.Length,replacement));
            return edits;
        });

        static string Collapsed(string value)
        {
            var result = new StringBuilder(value.Length);
            foreach (char c in value)
                if (!char.IsWhiteSpace(c)) result.Append(c);
                else if (result.Length == 0 || result[^1] != ' ') result.Append(' ');
            return result.ToString();
        }

        static string Bare(string value) => string.Concat(value.Where(c => !char.IsWhiteSpace(c) && c is not ('-' or '\u00ad' or '\u2010')));
    }

    /// <summary>Replace everything a pattern finds in the paragraphs of the pages, whose lines are one text for it.</summary>
    /// <param name="replacement">What comes in its place. "$1" and the like stand for what the groups of the pattern have found.</param>
    /// <inheritdoc cref="ReplaceText(string, string, bool, IReadOnlyList{int}?, bool)"/>
    public int ReplaceText(Regex pattern,string replacement,IReadOnlyList<int>? pages = null,bool wrap = true)
    {
        ArgumentNullException.ThrowIfNull(pattern);
        ArgumentNullException.ThrowIfNull(replacement);
        return ReplaceText(pages,wrap,_ => true,said => pattern.Matches(said).Where(m => m.Length != 0).Select(m => new TextEdit(m.Index,m.Length,m.Result(replacement))).ToList());
    }

    int ReplaceText(IReadOnlyList<int>? pages,bool wrap,Func<string,bool> possible,Func<string,List<TextEdit>> find)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        document.RequireContentChange();
        int count = 0;
        Step("Replace text",(pdf,plan) => pdf.BuildTextChanges(plan,(pages == null ? Enumerable.Range(1,PageCount) : Checked(pages).Distinct().Order()).Where(p => possible(pdf.Text(p))),(_,reading) =>
        {
            var changes = new List<(PageReading.Paragraph,IReadOnlyList<TextEdit>)>();
            foreach (var paragraph in reading.Paragraphs)
            {
                CancellationToken.ThrowIfCancellationRequested();
                if (paragraph.Lines.All(l => l.Letters.All(c => c.Mark.Look?.Blank == true))) continue;
                string said = reading.Say(paragraph).Text;
                var found = find(said);
                count += found.Count;
                if (found.Select(e => e.Least(said)).OfType<TextEdit>().ToList() is { Count:>0 } edits) changes.Add((paragraph,edits));
            }
            return changes;
        },wrap,CancellationToken));
        return count;
    }

    /// <summary>Replace a part of the text of a page.</summary>
    /// <param name="range">Where it stands in the text of the page (<see cref="PdfDocument.PageText"/>). Without a length something
    /// new comes to its place.</param>
    /// <inheritdoc cref="ReplaceText(string, string, bool, IReadOnlyList{int}?, bool)"/>
    public void ReplaceText(int page,PdfTextRange range,string text,bool wrap = true)
    {
        ArgumentNullException.ThrowIfNull(text);
        ChangeRange("Replace text",page,range,text,null,wrap);
    }

    /// <summary>Give a part of the text of a page another look.</summary>
    /// <param name="range">Where it stands in the text of the page (<see cref="PdfDocument.PageText"/>).</param>
    /// <param name="look">What changes. Everything else stays as it is, for each letter.</param>
    /// <param name="wrap">Whether lines are broken anew if the text needs more room than before, or less.</param>
    public void FormatText(int page,PdfTextRange range,PdfTextLook look,bool wrap = true)
    {
        ArgumentNullException.ThrowIfNull(look);
        look.Check(nameof(look));
        if (range.Length <= 0) throw new ArgumentException("Expected a part of the text.",nameof(range));
        ChangeRange("Format text",page,range,null,look,wrap);
    }

    void ChangeRange(string name,int page,PdfTextRange range,string? text,PdfTextLook? look,bool wrap)
    {
        Checked([page]);
        document.RequireContentChange();
        if (range.Start < 0 || range.Length < 0 || range.Start+range.Length > document.PageText(page).Text.Length) throw new ArgumentOutOfRangeException(nameof(range));
        Step(name,(pdf,plan) => pdf.BuildTextChanges(plan,[page],(_,reading) => Parts(reading,range,text?.ReplaceLineEndings("\n"),look) ??
            throw new ArgumentException("There is no text at this place that could be changed.",nameof(range)),wrap,CancellationToken));
    }

    // Which parts of the paragraphs of a page a range of its text is. New text comes into the first one.
    static List<(PageReading.Paragraph,IReadOnlyList<TextEdit>)>? Parts(PageReading reading,PdfTextRange range,string? text,PdfTextLook? look)
    {
        var result = new List<(PageReading.Paragraph,IReadOnlyList<TextEdit>)>();
        range = reading.Seen(range);
        int end = range.Start+range.Length;
        bool any = false;
        foreach (var paragraph in reading.Paragraphs)
        {
            if (!paragraph.Lines.Any(l => l.Letters.Any(c => c.Start <= end && c.End >= range.Start))) continue;
            int from = int.MaxValue, to = -1;
            var (said,pieces) = reading.Say(paragraph);
            foreach (var piece in pieces)
            {
                if (piece.Letter is not { } letter || letter.End <= letter.Start) continue;
                int size = piece.End-piece.Start;
                if (range.Length == 0)
                {
                    // Before a letter, or behind the last one.
                    if (letter.Start <= range.Start && letter.End > range.Start) (from,to) = (piece.Start+Math.Min(range.Start-letter.Start,size),0);
                    else if (letter.End == range.Start && to < 0) (from,to) = (piece.End,0);
                    continue;
                }
                if (letter.Start >= end || letter.End <= range.Start) continue;
                from = Math.Min(from,piece.Start+Math.Clamp(range.Start-letter.Start,0,size));
                to = Math.Max(to,piece.End-Math.Clamp(letter.End-end,0,size));
            }
            if (to < 0) continue;
            if (range.Length == 0) return [(paragraph,[new(from,0,text)])];
            if (to <= from) continue;
            if (new TextEdit(from,to-from,text == null || !any ? text : "",look).Least(said) is { } edit) result.Add((paragraph,[edit]));
            any = true;
        }
        return any ? result : null;
    }

    /// <summary>Let a paragraph say something else. Words that it had before keep their look, and new ones get the one of the words
    /// whose place they take.</summary>
    /// <param name="item">A text out of <see cref="PdfDocument.PageItems"/>.</param>
    /// <param name="text">All it says from now on. It can have several lines.</param>
    /// <param name="wrap">Whether lines are broken anew where it is necessary. Otherwise they get as long as their text needs.</param>
    public void ChangeText(PdfTextItem item,string text,bool wrap = true)
    {
        ArgumentNullException.ThrowIfNull(text);
        text = text.ReplaceLineEndings("\n");
        ChangeItem("Change text",item,said =>
        {
            var (before,after) = (TextDifference.Words(said),TextDifference.Words(text));
            return TextDifference.Between(before.ConvertAll(w => said[w.Start..w.End]),after.ConvertAll(w => text[w.Start..w.End]),CancellationToken).ConvertAll(c =>
            {
                int start = c.Before < before.Count ? before[c.Before].Start : said.Length, end = c.CountBefore == 0 ? start : before[c.Before+c.CountBefore-1].End;
                return new TextEdit(start,end-start,c.CountAfter == 0 ? "" : text[after[c.After].Start..after[c.After+c.CountAfter-1].End]);
            });
        },wrap);
    }

    /// <summary>Replace a part of a paragraph.</summary>
    /// <param name="item">A text out of <see cref="PdfDocument.PageItems"/>.</param>
    /// <param name="range">Where it stands in <see cref="PdfTextItem.Text"/>. Without a length something new comes to its place.</param>
    /// <param name="wrap">Whether lines are broken anew where it is necessary. Otherwise they get as long as their text needs.</param>
    public void ReplaceText(PdfTextItem item,PdfTextRange range,string text,bool wrap = true)
    {
        ArgumentNullException.ThrowIfNull(text);
        ChangeItem("Replace text",item,said => [Inside(said,range,text.ReplaceLineEndings("\n"),null)],wrap);
    }

    /// <summary>Give a part of a paragraph another look.</summary>
    /// <param name="item">A text out of <see cref="PdfDocument.PageItems"/>.</param>
    /// <param name="range">Where it stands in <see cref="PdfTextItem.Text"/>.</param>
    /// <param name="look">What changes. Everything else stays as it is, for each letter.</param>
    /// <param name="wrap">Whether lines are broken anew if the text needs more room than before, or less.</param>
    public void FormatText(PdfTextItem item,PdfTextRange range,PdfTextLook look,bool wrap = true)
    {
        ArgumentNullException.ThrowIfNull(look);
        look.Check(nameof(look));
        if (range.Length <= 0) throw new ArgumentException("Expected a part of the text.",nameof(range));
        ChangeItem("Format text",item,said => [Inside(said,range,null,look)],wrap);
    }

    /// <summary>Give a whole paragraph another look.</summary>
    /// <param name="item">A text out of <see cref="PdfDocument.PageItems"/>.</param>
    /// <param name="look">What changes. Everything else stays as it is, for each letter.</param>
    public void FormatText(PdfTextItem item,PdfTextLook look)
    {
        ArgumentNullException.ThrowIfNull(item);
        FormatText(item,new(0,item.Text.Length),look);
    }

    static TextEdit Inside(string said,PdfTextRange range,string? text,PdfTextLook? look) =>
        range.Start < 0 || range.Length < 0 || range.Length > said.Length-range.Start ? throw new ArgumentOutOfRangeException(nameof(range)) : new(range.Start,range.Length,text,look);

    void ChangeItem(string name,PdfTextItem item,Func<string,IReadOnlyList<TextEdit>> edits,bool wrap)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(item);
        document.RequireContentChange();
        var wanted = edits(item.Text).Select(e => e.Least(item.Text)).OfType<TextEdit>().ToArray();
        Step(name,(pdf,plan) => pdf.BuildTextChange(plan,item,wanted,wrap,CancellationToken));
    }

    /// <summary>Write something new on a page, for example <c>session.AddText(1, "Copy", new PdfPoint(72, 72))</c>. Its lines are as
    /// long as they are.</summary>
    /// <param name="place">Its upper left corner on the page as it is shown.</param>
    /// <param name="format">Without one the text is black and has the size 12.</param>
    /// <returns>The area it takes.</returns>
    public PdfQuad AddText(int page,string text,PdfPoint place,PdfTextFormat? format = null) => AddText(page,text,new(place,place,place,place),format,false);

    /// <summary>Write something new into an area of a page. The lines are broken where it ends.</summary>
    /// <param name="area">Where the text begins, and how long its lines can be. The text runs along the upper side, so it can be turned.
    /// The area only needs a height if the text is to fill it.</param>
    /// <param name="format">Without one the text is black and has the size 12. A size of 0 makes the letters as large as the area allows.</param>
    /// <returns>The area it takes. It can be higher than the given one.</returns>
    public PdfQuad AddText(int page,string text,PdfQuad area,PdfTextFormat? format = null) => AddText(page,text,area,format,true);

    PdfQuad AddText(int page,string text,PdfQuad area,PdfTextFormat? format,bool wrap)
    {
        Checked([page]);
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        format ??= new();
        format.Check(nameof(format));
        if (!wrap && format.Size == 0) throw new ArgumentException("Expected a size for the letters.",nameof(format));
        PdfDocument.CheckArea(area,nameof(area),wrap,format.Size == 0);
        PdfQuad taken = default;
        Step("Add text",(pdf,plan) => taken = pdf.BuildNewText(plan,page,text,area,format,wrap,CancellationToken));
        return taken;
    }

    /// <summary>Put a picture on a page: <c>session.AddPicture(1, data, new PdfViewBox(72, 72, 200, 0))</c>.</summary>
    /// <param name="picture">A file in one of the formats PNG, JPEG, GIF, BMP and TIFF, or a PDF file, of which one page is taken.</param>
    /// <param name="area">Its place on the page as it is shown. Without a height it follows from the width, and the other way around.
    /// Without both the picture has its own size.</param>
    /// <returns>The area it takes.</returns>
    public PdfQuad AddPicture(int page,byte[] picture,PdfQuad area,PdfPictureOptions? options = null)
    {
        Checked([page]);
        ArgumentNullException.ThrowIfNull(picture);
        options ??= new();
        options.Check(nameof(options));
        PdfDocument.CheckArea(area,nameof(area),false,false);
        PdfQuad taken = default;
        Step("Add picture",(pdf,plan) => taken = pdf.BuildNewPicture(plan,page,picture,area,options,CancellationToken));
        return taken;
    }

    /// <summary>Show another picture in place of one. It gets the area of the old one and keeps its own proportions within it.</summary>
    /// <param name="item">A picture out of <see cref="PdfDocument.PageItems"/>.</param>
    /// <param name="picture">A file in one of the formats PNG, JPEG, GIF, BMP and TIFF, or a PDF file, of which one page is taken.</param>
    /// <param name="everywhere">Whether it takes the place of the old one wherever the document shows that, for example on every page.</param>
    /// <param name="options">Without a new description the picture keeps the one it had.</param>
    public void ReplacePicture(PdfPictureItem item,byte[] picture,bool everywhere = false,PdfPictureOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(item);
        ArgumentNullException.ThrowIfNull(picture);
        options ??= new();
        options.Check(nameof(options));
        if (options.Opacity != 1 || options.Behind) throw new ArgumentException("The new picture has the place and the opacity of the old one.",nameof(options));
        Together("Replace picture",() =>
        {
            Step("Replace picture",(pdf,plan) => pdf.BuildPictureReplacement(plan,item,picture,options,everywhere,CancellationToken));
            if (options.Description == null) return;
            // Its place among the items stays the same.
            var now = document.PageItems(item.Page).OfType<PdfPictureItem>().FirstOrDefault(p => p.Index == item.Index);
            if (now != null) Step("Describe picture",(pdf,plan) => pdf.BuildPictureDescription(plan,now,options.Description,CancellationToken));
        });
    }

    /// <summary>Show only a part of a picture. The rest of it stays in the file until <see cref="RemoveHiddenData"/> takes it away.</summary>
    /// <param name="item">A picture out of <see cref="PdfDocument.PageItems"/>.</param>
    /// <param name="left">How much goes on its left side, as a share of its width.</param>
    /// <param name="top">How much goes at its top, as a share of its height.</param>
    public void CropPicture(PdfPictureItem item,double left,double top,double right,double bottom)
    {
        ArgumentNullException.ThrowIfNull(item);
        if (!(left >= 0 && top >= 0 && right >= 0 && bottom >= 0 && left+right < 1 && top+bottom < 1)) throw new ArgumentException("Expected shares of a picture of which something is left.");
        Step("Crop picture",(pdf,plan) => pdf.BuildPictureCrop(plan,item,(left,top,right,bottom),CancellationToken));
    }

    /// <summary>Say what a picture shows, for those who cannot see it.</summary>
    /// <param name="item">A picture out of <see cref="PdfDocument.PageItems"/>.</param>
    /// <param name="description">None takes it away.</param>
    public void DescribePicture(PdfPictureItem item,string? description)
    {
        ArgumentNullException.ThrowIfNull(item);
        Step("Describe picture",(pdf,plan) => pdf.BuildPictureDescription(plan,item,description,CancellationToken));
    }

    static string Named(string what,IReadOnlyList<PdfPageItem> items) => what+items switch
    {
        [PdfTextItem] => " text", [PdfPictureItem] => " picture", [PdfDrawingItem] => " drawing", _ => " items"
    };

    static PdfPageItem[] Given(IReadOnlyList<PdfPageItem> items)
    {
        ArgumentNullException.ThrowIfNull(items);
        if (items.Any(i => i == null)) throw new ArgumentException("Expected items that were read from the document.",nameof(items));
        return items.ToArray();
    }

    /// <summary>Take texts, pictures and drawings away from their pages. The links over them go as well. What lies behind them can
    /// be seen then.</summary>
    /// <param name="items">Some of <see cref="PdfDocument.PageItems"/>.</param>
    public void DeleteItems(params IReadOnlyList<PdfPageItem> items)
    {
        if (Given(items) is not { Length:>0 } some) return;
        Step(Named("Delete",some),(pdf,plan) => pdf.BuildItemChange(plan,some,null,CancellationToken));
    }

    /// <summary>Move texts, pictures and drawings on their pages, with the links and marks over them.</summary>
    /// <param name="dx">How far to the right, in points.</param>
    /// <param name="dy">How far down, in points.</param>
    /// <param name="items">Some of <see cref="PdfDocument.PageItems"/>.</param>
    public void MoveItems(double dx,double dy,params IReadOnlyList<PdfPageItem> items)
    {
        if (!(Math.Abs(dx) <= 1e6 && Math.Abs(dy) <= 1e6)) throw new ArgumentException("Expected a way on the page.");
        if (Given(items) is not { Length:>0 } some || dx == 0 && dy == 0) return;
        Step(Named("Move",some),(pdf,plan) => pdf.BuildItemChange(plan,some,Html.Matrix.Translate(dx,dy),CancellationToken));
    }

    /// <summary>Give a text, a picture or a drawing another area: another place, another size, turned or in a mirror. For example
    /// <c>session.PlaceItem(picture, picture.Area.Turned(90))</c>.</summary>
    /// <param name="item">One of <see cref="PdfDocument.PageItems"/>.</param>
    /// <param name="area">Its corners take the place of those of <see cref="PdfPageItem.Area"/>.</param>
    public void PlaceItem(PdfPageItem item,PdfQuad area)
    {
        ArgumentNullException.ThrowIfNull(item);
        PlaceItems(item.Area,area,item);
    }

    /// <summary>Give several items other places together, so that what fills one area fills another one afterwards.</summary>
    /// <param name="items">Some of <see cref="PdfDocument.PageItems"/>.</param>
    public void PlaceItems(PdfQuad from,PdfQuad to,params IReadOnlyList<PdfPageItem> items)
    {
        PdfDocument.CheckArea(from,nameof(from),false,false);
        PdfDocument.CheckArea(to,nameof(to),false,false);
        if (Given(items) is not { Length:>0 } some || from == to) return;
        var change = PdfDocument.Change(from,to) ?? throw new ArgumentException("Expected an area with a width and a height.",nameof(to));
        Step(Named("Place",some),(pdf,plan) => pdf.BuildItemChange(plan,some,change,CancellationToken));
    }
}
