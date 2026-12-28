using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfEditSession
{
    /// <summary>Make an area of a page lead somewhere.</summary>
    /// <returns>The link as the document has it now.</returns>
    public PdfLink AddLink(int page,PdfLink link) => AddLinks(page,link)[0];

    /// <summary>Put links on a page in one step.</summary>
    /// <inheritdoc cref="AddLink"/>
    public IReadOnlyList<PdfLink> AddLinks(int page,params IReadOnlyList<PdfLink> links)
    {
        Checked([page]);
        ArgumentNullException.ThrowIfNull(links);
        return Add(links.Count == 1 ? "Add link" : "Add links",links.Select(l => (page,l)).ToArray());
    }

    IReadOnlyList<PdfLink> Add(string name,IReadOnlyList<(int Page,PdfLink Link)> links)
    {
        if (links.Count == 0) return [];
        if (links.Any(l => l.Link == null)) throw new ArgumentNullException(nameof(links));
        IReadOnlyList<int> places = [];
        Step(name,(pdf,plan) => places = pdf.BuildLinks(plan,links,CancellationToken));
        var stored = links.Select(l => l.Page).Distinct().ToDictionary(p => p,p => document.Links(p).ToDictionary(l => l.Index));
        return links.Select((l,i) => stored[l.Page][places[i]]).ToArray();
    }

    /// <summary>Make some of the text of a page lead somewhere.</summary>
    /// <param name="range">The text, as <see cref="PdfDocument.PageText"/> gives it.</param>
    public PdfLink LinkText(int page,PdfTextRange range,PdfTarget target)
    {
        Checked([page]);
        ArgumentNullException.ThrowIfNull(target);
        var text = document.PageText(page);
        var areas = text.Areas(range);
        if (areas.Count == 0) throw new ArgumentException("There is no text for a link.",nameof(range));
        return Add("Add link",[(page,new PdfLink(areas,target) { Description = Said(text.Text,range) })])[0];
    }

    /// <summary>Make a text lead somewhere, wherever it stands.</summary>
    /// <param name="pages">The pages to look at, all of them without a list.</param>
    /// <returns>The links, one for each place where the text stands.</returns>
    public IReadOnlyList<PdfLink> LinkText(string text,PdfTarget target,bool matchCase = false,IReadOnlyList<int>? pages = null)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        ArgumentNullException.ThrowIfNull(target);
        var wanted = pages == null ? null : Checked(pages).ToHashSet();
        var links = new List<(int,PdfLink)>();
        PdfPageText? page = null;
        foreach (var hit in document.FindText(text,matchCase,cancellationToken:CancellationToken))
        {
            if (wanted?.Contains(hit.Page) == false) continue;
            if (page?.Page != hit.Page) page = document.PageText(hit.Page);
            var range = new PdfTextRange(hit.Start,hit.Length);
            if (page.Areas(range) is { Count:>0 } areas) links.Add((hit.Page,new(areas,target) { Description = Said(page.Text,range) }));
        }
        return Add("Add links",links);
    }

    /// <summary>Make the addresses that stand in the text lead where they say: web addresses, also those that only begin
    /// with www, and mail addresses. Where a link is already, nothing changes.</summary>
    /// <param name="pages"><inheritdoc cref="LinkText(string, PdfTarget, bool, IReadOnlyList{int}?)" path="/param[@name='pages']"/></param>
    /// <returns>The new links.</returns>
    public IReadOnlyList<PdfLink> LinkAddresses(IReadOnlyList<int>? pages = null)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        var links = new List<(int,PdfLink)>();
        foreach (int number in pages == null ? Enumerable.Range(1,PageCount) : Checked(pages))
        {
            CancellationToken.ThrowIfCancellationRequested();
            var text = document.PageText(number);
            IReadOnlyList<PdfLink>? there = null;
            foreach (var (range,address) in PdfDocument.Addresses(text.Text))
            {
                if (text.Areas(range) is not { Count:>0 } areas || PdfFile.LinkAddress(address) == null) continue;
                var box = areas[0].Bounds;
                double x = box.Left+box.Width/2, y = box.Top+box.Height/2;
                there ??= document.Links(number);
                if (there.Any(l => l.Areas.Any(a => a.Bounds is var b && x >= b.Left && x <= b.Left+b.Width && y >= b.Top && y <= b.Top+b.Height))) continue;
                links.Add((number,new(areas,new PdfWebTarget(address)) { Description = Said(text.Text,range) }));
            }
        }
        return Add("Add links to addresses",links);
    }

    static string Said(string text,PdfTextRange range) => string.Join(' ',text.Substring(range.Start,range.Length).Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries));

    /// <summary>Change a link: its target, its place or its frame. Only that is written in which the given one differs from
    /// the one in the document.</summary>
    /// <param name="link">A link that was read or returned before, with other values:
    /// <c>session.ChangeLink(link with { Target = new PdfPageTarget(3) })</c>.</param>
    /// <returns>The link as the document has it now.</returns>
    public PdfLink ChangeLink(PdfLink link)
    {
        ArgumentNullException.ThrowIfNull(link);
        Step("Change link",(pdf,plan) => pdf.BuildLinkChange(plan,link,CancellationToken));
        return document.Links(link.Page).First(l => l.Index == link.Index);
    }

    /// <summary>Delete links. The text they lie over stays.</summary>
    public void DeleteLinks(params IReadOnlyList<PdfLink> links)
    {
        ArgumentNullException.ThrowIfNull(links);
        if (links.Count == 0) return;
        Step(links.Count == 1 ? "Delete link" : "Delete links",(pdf,plan) => pdf.BuildLinkDeletion(plan,links,CancellationToken));
    }
}
