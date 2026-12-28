using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

// Steps of an editing session that change the bookmarks.
public sealed partial class PdfDocument
{
    /// <summary>12.3.3. Give the document this list of bookmarks. Those that were read from it keep what the API does not
    /// know about them, and only what is different is written.</summary>
    internal void BuildBookmarks(ObjectPlan plan,IReadOnlyList<PdfBookmark> wanted,CancellationToken token)
    {
        RequireAssembly();
        if (wanted.Count > 250_000) throw new NotSupportedException("PDF outline count limit.");
        var objects = new PdfFile.PlannedObjects(file,plan);
        var outline = new PdfFile.OutlineEditor(objects,file.ReferenceTo(file.Catalog),token);
        var known = outline.Items.ToList();
        if (known.Count != bookmarks.Count) throw new InvalidDataException("Ambiguous PDF outline.");
        var used = new HashSet<int>();
        var order = new List<(PdfFile.OutlineEditor.Item,int)>(wanted.Count);
        foreach (var bookmark in wanted)
        {
            token.ThrowIfCancellationRequested();
            if (bookmark?.Title == null) throw new ArgumentException("Expected a bookmark with a title.",nameof(wanted));
            if (bookmark.Level < 0) throw new ArgumentException("Expected a level from zero.",nameof(wanted));
            if (bookmark.Color > 0xffffff) throw new ArgumentException("Expected a color as 0xRRGGBB.",nameof(wanted));
            if (bookmark.Index >= known.Count) throw new InvalidOperationException("The document does not have this bookmark any more.");
            // One that is in the list twice becomes another one with the same values.
            bool kept = bookmark.Index >= 0 && used.Add(bookmark.Index);
            var item = kept ? known[bookmark.Index] : new();
            var before = kept ? bookmarks[bookmark.Index] : new PdfBookmark("",null,0);
            if (!kept || bookmark.Title != before.Title) outline.Set(item,"Title",PdfFile.TextBytes(OneLine(bookmark.Title)));
            // 12.3.3. Letters of another kind and color came with PDF 1.4.
            if ((bookmark.Bold,bookmark.Italic,bookmark.Color) != (before.Bold,before.Italic,before.Color)) RequireVersion(objects,"1.4");
            if ((bookmark.Bold,bookmark.Italic) != (before.Bold,before.Italic))
            {
                int flags = (int)(objects.Number(item.Values.Get("F")) ?? 0) & ~3 | (bookmark.Bold ? 2 : 0) | (bookmark.Italic ? 1 : 0);
                outline.Set(item,"F",flags == 0 ? null : (double)flags);
            }
            if (bookmark.Color != before.Color)
                outline.Set(item,"C",bookmark.Color is uint c ? new object[] { Part(c >> 16),Part(c >> 8),Part(c) } : null);
            // The page counts if it is the only thing that has been given or changed.
            var target = bookmark.Page is int page && (bookmark.Target == null || kept && page != before.Page && bookmark.Target == before.Target)
                ? new PdfPageTarget(page) : bookmark.Page == null && kept && before.Page != null && bookmark.Target == before.Target ? null : bookmark.Target;
            if (!SameTarget(target,before.Target))
            {
                var (destination,action) = WrittenTarget(target);
                outline.Set(item,"Dest",destination);
                outline.Set(item,"A",action);
                // The part of the document it stood for is another one now.
                outline.Set(item,"SE",null);
            }
            if (!kept || bookmark.InitiallyOpen != before.InitiallyOpen) item.Open = bookmark.InitiallyOpen;
            order.Add((item,bookmark.Level));
        }
        outline.Arrange(order);
        outline.Write();

        static object Part(uint value) => Math.Round((value & 255)/255d,4);
    }

    static string OneLine(string text)
    {
        const int most = 2000;
        var line = new StringBuilder(Math.Min(text.Length,most));
        bool blank = false;
        foreach (char c in text)
        {
            if (char.IsWhiteSpace(c) || char.IsControl(c))
            {
                blank = line.Length > 0;
                continue;
            }
            if (line.Length >= most) return line.Append('…').ToString();
            if (blank) line.Append(' ');
            blank = false;
            line.Append(c);
        }
        return line.ToString();
    }

    /// <summary>The headings of a tagged document as bookmarks, the highest of them on the first level.</summary>
    internal IReadOnlyList<PdfBookmark> HeadingBookmarks(int levels,CancellationToken token)
    {
        CheckExtraction();
        var found = new List<(PdfStructureElement Element,int Level,List<PdfStructureElement> Pieces)>();
        // An unnumbered heading is one for the section it stands in.
        int sections = 0;
        List<PdfStructureElement>? pieces = null;
        PdfStructureElement? open = null;
        foreach (var (position,leaving) in WalkStructure(Tagged.Roots,e => e.IsStandard && e.Role is "Artifact" or "Private"))
        {
            token.ThrowIfCancellationRequested();
            var item = position.Element;
            if (item.IsStandard && item.Role is "Sect" or "Art" or "Part") sections += leaving ? -1 : 1;
            if (open == null && !leaving && item.IsStandard && (item.IsNumberedHeading || item.Role == "H"))
            {
                int level = item.Role == "H" ? Math.Max(1,sections) : int.TryParse(item.Role.AsSpan(1),out int n) ? n : int.MaxValue;
                if (level > levels) continue;
                open = item;
                found.Add((item,level,pieces = []));
            }
            else if (leaving && item == open) open = null;
            else if (open != null && !leaving && item.Page != null && item.MarkedContentId != null) pieces!.Add(item);
        }
        if (found.Count == 0) return [];
        // Every page with headings is read once.
        var wanted = found.SelectMany(f => f.Pieces).Select(p => p.Page!.Value).Distinct().Order().ToArray();
        var texts = new Dictionary<(int,Dict?,int),(string Text,PdfViewBox? Box)>();
        foreach (int number in wanted)
        {
            token.ThrowIfCancellationRequested();
            if (number < 1 || number > PageCount) continue;
            var page = Page(number);
            var map = new TextRangeMap(page.Width,page.Height);
            var result = RenderPage(page,number,false,textAreas:map);
            foreach (var (key,(text,_)) in result.AlternateSpans) texts[(number,key.Stream,key.Id)] = (text.Value,map.Around(key.Stream,key.Id));
        }
        var bookmarks = new List<PdfBookmark>();
        foreach (var (element,level,own) in found)
        {
            var parts = own.Select(p => (Page:p.Page!.Value,Said:texts.GetValueOrDefault((p.Page!.Value,p.Stream,p.MarkedContentId!.Value)))).ToList();
            string title = OneLine(element.ActualText ?? string.Concat(parts.Select(p => p.Said.Text)));
            if (title.Length == 0) title = OneLine(element.AlternateText.Length != 0 ? element.AlternateText : element.Title);
            if (title.Length == 0 || (parts.Count != 0 ? parts[0].Page : element.FirstContentPage) is not int number || number < 1 || number > PageCount) continue;
            var boxes = parts.Where(p => p.Page == number).Select(p => p.Said.Box).OfType<PdfViewBox>().ToList();
            bookmarks.Add(new(title,number,level)
            {
                Target = boxes.Count == 0 ? new PdfPageTarget(number) :
                    new PdfPageTarget(number,new PdfPoint(Math.Round(Math.Max(0,boxes.Min(b => b.Left)-3),2),Math.Round(boxes.Min(b => b.Top),2)))
            });
        }
        int first = bookmarks.Count == 0 ? 0 : bookmarks.Min(b => b.Level);
        return bookmarks.Select(b => b with { Level = b.Level-first }).ToArray();
    }
}
