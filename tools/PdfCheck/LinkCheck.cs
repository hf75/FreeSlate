using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;
using FreeSlate;

// Links and bookmarks, and what they lead to, as a request describes them and as a document has them.
internal static class LinkCheck
{
    // One of: a page with a place, an area or a view, a web address, the path of a file, a command, a form that is
    // emptied or sent, fields that are hidden or shown, a script, or "none".
    internal sealed record Goal(int? Page = null,double[]? Place = null,double? Zoom = null,double[]? Area = null,string? View = null,double? X = null,double? Y = null,
        string? Address = null,string? Path = null,string? Named = null,bool? Window = null,string? Command = null,bool Reset = false,PdfSubmitFormat? Send = null,
        string[]? Fields = null,bool Others = false,bool None = false,string? Script = null,bool? Hide = null)
    {
        internal PdfTarget? New() =>
            None ? null : Script != null ? new PdfScriptTarget(Script) : Hide is { } hide ? new PdfHideTarget(Fields!,hide) : Path != null ? new PdfFileTarget(Path) { Page = Page,Place = Named,NewWindow = Window } :
            Send is { } format ? new PdfSubmitTarget(Address!,format) { Fields = Fields,Others = Others } : Address != null ? new PdfWebTarget(Address) :
            Command != null ? new PdfCommandTarget(Command) : Reset ? new PdfResetTarget(Fields,Others) :
            View != null ? new PdfPageTarget(new PdfViewTarget(Page!.Value,View,X,Y,Zoom,Area is { } a ? new(a[0],a[1],a[2],a[3]) : null)) :
            Area != null ? new PdfPageTarget(Page!.Value,new PdfViewBox(Area[0],Area[1],Area[2],Area[3])) :
            Place != null ? new PdfPageTarget(Page!.Value,new PdfPoint(Place[0],Place[1]),Zoom) : new PdfPageTarget(Page!.Value);
    }

    // Everything is optional: what is not given stays as it is.
    internal sealed record Lead(double[][]? Areas = null,double[]? Area = null,Goal? Target = null,string? Description = null,double? Width = null,
        string? Color = null,double[]? Dashes = null,PdfLinkEffect? Effect = null)
    {
        internal PdfLink New() => On(new PdfLink([],null));

        internal PdfLink On(PdfLink l) => l with
        {
            Areas = Areas?.Select(CommentCheck.Note.Quad).ToArray() ?? (Area != null ? [CommentCheck.Note.Quad(Area)] : l.Areas), Target = Target != null ? Target.New() : l.Target,
            Description = Description ?? l.Description, Width = Width ?? l.Width, Color = CommentCheck.Note.Rgb(Color,l.Color), Dashes = Dashes ?? l.Dashes, Effect = Effect ?? l.Effect
        };
    }

    // A bookmark that is new or, with an index, one that is there already, with other values. "Nowhere" takes away what it leads to.
    internal sealed record Mark(int? Index = null,string? Title = null,int? Page = null,int? Level = null,Goal? Target = null,bool? Open = null,bool? Bold = null,
        bool? Italic = null,string? Color = null,bool Nowhere = false)
    {
        internal PdfBookmark On(IReadOnlyList<PdfBookmark> all)
        {
            var b = Index is int at ? all[at] : new PdfBookmark(Title!,null,0);
            b = b with
            {
                Title = Title ?? b.Title, Level = Level ?? b.Level, InitiallyOpen = Open ?? b.InitiallyOpen, Bold = Bold ?? b.Bold, Italic = Italic ?? b.Italic,
                Color = CommentCheck.Note.Rgb(Color,b.Color), Target = Target != null ? Target.New() : b.Target, Page = Page ?? b.Page
            };
            return Nowhere ? b with { Page = null,Target = null } : b;
        }
    }

    static readonly JsonSerializerOptions Json = new() { Converters = { new JsonStringEnumConverter() } };

    static JsonObject Told(PdfBookmark bookmark)
    {
        var item = JsonSerializer.SerializeToNode(bookmark,Json)!.AsObject();
        item["Target"] = Told(bookmark.Target);
        return item;
    }

    internal static int Bookmarks(PdfDocument pdf)
    {
        using (pdf) Console.WriteLine(JsonSerializer.Serialize(pdf.Bookmarks.Select(Told)));
        return 0;
    }

    // What something leads to, with the name of its type.
    internal static JsonNode? Told(PdfTarget? target)
    {
        if (target == null) return null;
        var item = JsonSerializer.SerializeToNode(target,target.GetType(),Json)!.AsObject();
        item["Is"] = target.GetType().Name;
        return item;
    }

    // All links of a document, one list for each page.
    internal static int List(PdfDocument pdf)
    {
        using (pdf)
            Console.WriteLine(JsonSerializer.Serialize(Enumerable.Range(1,pdf.PageCount).Select(n => pdf.Links(n).Select(l =>
            {
                var item = JsonSerializer.SerializeToNode(l,Json)!.AsObject();
                item["Target"] = Told(l.Target);
                return item;
            }))));
        return 0;
    }

    // One step of a session that has to do with links or bookmarks. False for others.
    internal static bool Apply(PdfEditSession session,EditCheck.Change step)
    {
        PdfLink Chosen()
        {
            var all = session.Document.Links(step.At);
            return step.Index < 0 ? all[^-step.Index] : all.First(l => l.Index == step.Index);
        }
        void Known(IEnumerable<PdfLink> links)
        {
            // What is returned is what is read.
            foreach (var one in links)
                if (Text(one) != Text(session.Document.Links(one.Page).First(l => l.Index == one.Index))) throw new InvalidDataException("Expected the link as it was stored.");
        }
        void Listed(IEnumerable<PdfBookmark> bookmarks)
        {
            foreach (var one in bookmarks)
                if (Told(one).ToJsonString() != Told(session.Document.Bookmarks[one.Index]).ToJsonString()) throw new InvalidDataException("Expected the bookmark as it was stored.");
        }
        switch (step.Do)
        {
            case "link":
                Known(step.Last > 0 ? [session.LinkText(step.At,new PdfTextRange(step.First,step.Last),step.Link!.Target!.New()!)] :
                    step.Text != null ? session.LinkText(step.Text,step.Link!.Target!.New()!,step.By != 0,step.Pages) :
                    session.AddLinks(step.At,(step.Links ?? [step.Link!]).Select(l => l.New()).ToArray()));
                break;
            case "relink": Known([session.ChangeLink(step.Link!.On(Chosen()))]); break;
            case "unlink":
                var there = session.Document.Links(step.At);
                session.DeleteLinks(there.Where((l,i) => step.Indices == null || step.Indices.Contains(l.Index) || step.Indices.Contains(i-there.Count)).ToArray());
                break;
            case "addresses": Known(session.LinkAddresses(step.Pages)); break;
            case "bookmark": Listed([session.AddBookmark(step.Bookmark!.On(session.Document.Bookmarks),step.Index < 0 ? null : step.Index)]); break;
            case "rebookmark": Listed([session.ChangeBookmark(step.Bookmark!.On(session.Document.Bookmarks))]); break;
            case "movebookmark": Listed([session.MoveBookmark(session.Document.Bookmarks[step.Index],step.At,step.By)]); break;
            case "unbookmark": session.DeleteBookmarks(step.Indices!.Select(i => session.Document.Bookmarks[i]).ToArray()); break;
            case "bookmarks": session.SetBookmarks(step.Order!.Select(b => b.On(session.Document.Bookmarks)).ToArray()); break;
            case "headings": Listed(session.BookmarkHeadings(step.By == 0 ? 6 : step.By)); break;
            default: return false;
        }
        return true;

        static string Text(PdfLink link) => JsonSerializer.Serialize(link,Json)+Told(link.Target);
    }
}
