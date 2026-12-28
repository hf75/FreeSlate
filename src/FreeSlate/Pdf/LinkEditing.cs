using System.Text.RegularExpressions;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>The links of a page, in the order in which they lie over it.</summary>
        public IReadOnlyList<PdfLink> Links(int page)
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            var sheet = Page(page);
            var items = file.Array(sheet.Page.Get("Annots"));
            if (items.Length == 0) return [];
            var reader = new Interpreter(file,fonts,hidden,sheet,_ => null);
            var result = new List<PdfLink>();
            for (int i = 0; i < items.Length; i++)
                if (file.Dictionary(items[i]) is { Stream:null } own && file.Name(own.Get("Subtype")) == "Link")
                    result.Add(reader.ReadLink(own,ReadTarget(own)) with { Page = page,Index = i });
            return result.AsReadOnly();
        }

        /// <summary>The link as it stands now, for one that was read before.</summary>
        PdfLink Current(PdfLink link)
        {
            ArgumentNullException.ThrowIfNull(link);
            if (link.Page < 1 || link.Index < 0) throw new ArgumentException("Expected a link that was read from the document.",nameof(link));
            return (link.Page <= PageCount ? Links(link.Page).FirstOrDefault(l => l.Index == link.Index && l.Bounds == link.Bounds) : null) ??
                throw new InvalidOperationException("The document does not have this link any more.");
        }

        void RequireLinks()
        {
            RequireDocumentChange();
            if (pages.Any(p => p.Xfa != null)) throw new NotSupportedException("The pages of a dynamic form have no links.");
        }

        internal IReadOnlyList<int> BuildLinks(ObjectPlan plan,IReadOnlyList<(int Page,PdfLink Link)> links,CancellationToken token)
        {
            RequireLinks();
            var step = new AnnotationStep(this,plan,token);
            var places = step.AddLinks(links);
            step.Finish();
            return places;
        }

        internal void BuildLinkChange(ObjectPlan plan,PdfLink link,CancellationToken token)
        {
            RequireLinks();
            var step = new AnnotationStep(this,plan,token);
            step.ChangeLink(Current(link),link);
            if (!plan.Empty) step.Finish();
        }

        internal void BuildLinkDeletion(ObjectPlan plan,IReadOnlyList<PdfLink> links,CancellationToken token)
        {
            RequireLinks();
            var step = new AnnotationStep(this,plan,token);
            foreach (var group in links.Select(Current).GroupBy(l => l.Page)) step.Take(group.Key,group.Select(l => l.Index).ToHashSet());
            step.Finish();
        }

        sealed partial class AnnotationStep
        {
            internal IReadOnlyList<int> AddLinks(IReadOnlyList<(int Page,PdfLink Link)> links)
            {
                var result = new int[links.Count];
                foreach (var group in links.Select((l,i) => (l.Page,l.Link,At:i)).GroupBy(l => l.Page))
                {
                    var writer = Writer(group.Key);
                    var items = new List<object?>(Items(group.Key));
                    if (document.Version != "2.0" && items.Count+group.Count() > 8191) throw new InvalidDataException("PDF page annotation limit.");
                    foreach (var (_,link,at) in group)
                    {
                        token.ThrowIfCancellationRequested();
                        if (link.Target == null) throw new ArgumentException("Expected a target for a new link.",nameof(links));
                        var note = writer.Stored(link);
                        // 12.5.6.5. Areas of a link that are no upright boxes came with PDF 1.6.
                        if (note.ContainsKey("QuadPoints")) document.RequireVersion(objects,"1.6");
                        var (destination,action) = document.WrittenTarget(link.Target);
                        note["Type"] = "Annot";
                        if (string.CompareOrdinal(document.Version,"1.3") >= 0) note["P"] = document.file.ReferenceTo(document.Page(group.Key).Page);
                        note["F"] = 4d;
                        note[destination != null ? "Dest" : "A"] = destination ?? action;
                        var id = plan.Add(note);
                        created.Add((group.Key,id,null));
                        result[at] = items.Count;
                        items.Add(id);
                    }
                    lists[document.Page(group.Key).Page] = items.ToArray();
                }
                return result;
            }

            internal void ChangeLink(PdfLink before,PdfLink after)
            {
                var own = (Reference)Items(after.Page)[before.Index]!;
                var note = objects.Dictionary(own)!;
                var writer = Writer(after.Page);
                Dict old = writer.Stored(before,before), now = writer.Stored(after,before);
                bool placed = !objects.Alike(old.Get("Rect"),objects,now.Get("Rect")) || !objects.Alike(old.Get("QuadPoints"),objects,now.Get("QuadPoints"));
                foreach (string key in old.Keys.Union(now.Keys).Append("QuadPoints"))
                {
                    if (key is "Rect" or "QuadPoints" ? !placed : objects.Alike(old.Get(key),objects,now.Get(key))) continue;
                    if (note.ContainsKey(key) || now.ContainsKey(key)) objects.Set(own,key,now.Get(key));
                    if (key == "Border" && note.ContainsKey("BS")) objects.Set(own,"BS",null);
                }
                if (now.ContainsKey("QuadPoints") && placed) document.RequireVersion(objects,"1.6");
                // A look that somebody has made for it has the size and the color it had before.
                if (!plan.Empty && note.ContainsKey("AP")) objects.Set(own,"AP",null);
                if (SameTarget(before.Target,after.Target)) return;
                var (destination,action) = document.WrittenTarget(after.Target);
                foreach (var (key,value) in new[] { ("Dest",destination),("A",action),("PA",null) })
                    if (value != null || note.ContainsKey(key)) objects.Set(own,key,value);
            }

            /// <summary>Take annotations out of a page that nothing else belongs to.</summary>
            internal void Take(int number,IReadOnlySet<int> indices)
            {
                var items = Items(number);
                touched.Add(number);
                foreach (int index in indices) removed.Add((Reference)items[index]!);
                lists[document.Page(number).Page] = items.Where((_,i) => !indices.Contains(i)).ToArray();
            }
        }

        static bool SameTarget(PdfTarget? a,PdfTarget? b)
        {
            static bool Same(IReadOnlyList<string>? x,IReadOnlyList<string>? y) => x == null ? y == null : y != null && x.SequenceEqual(y);
            return (a,b) switch
            {
                (PdfResetTarget x,PdfResetTarget y) => x.Others == y.Others && Same(x.Fields,y.Fields),
                (PdfHideTarget x,PdfHideTarget y) => x.Hidden == y.Hidden && Same(x.Fields,y.Fields),
                (PdfSubmitTarget x,PdfSubmitTarget y) => x with { Fields = null } == y with { Fields = null } && Same(x.Fields,y.Fields),
                _ => a == b
            };
        }

        // An address in a text ends where a blank or a quotation mark is.
        [GeneratedRegex("""(?<![\p{L}\p{N}@./_-])(?:(?:https?|ftp)://|www\.(?=[\p{L}\p{N}]))[^\s<>"\u201c\u201d\u201e\u00ab\u00bb\u2039\u203a]+|(?<![\p{L}\p{N}._%+-])[A-Za-z0-9][A-Za-z0-9._%+-]*@[\p{L}\p{N}](?:[\p{L}\p{N}-]*\.)+\p{L}{2,}(?![\p{L}\p{N}])""",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant)]
        private static partial Regex Address();

        /// <summary>The addresses that stand in the text of a page, with where they stand.</summary>
        internal static IEnumerable<(PdfTextRange Range,string Address)> Addresses(string text)
        {
            foreach (Match match in Address().Matches(text))
            {
                string found = match.Value;
                // What ends a sentence or closes a bracket that was opened before is no part of it.
                while (found.Length > 0 && (".,;:!?'\u2019\u2026*".Contains(found[^1]) || found[^1] is ')' or ']' or '}' && found.Count(c => c == found[^1]) > found.Count(c => c == (found[^1] switch { ')' => '(',']' => '[',_ => '{' }))))
                    found = found[..^1];
                bool web = found.Contains("://",StringComparison.Ordinal), mail = !web && found.Contains('@') && !found.StartsWith("www.",StringComparison.OrdinalIgnoreCase);
                if (found.Length < 5 || web && found.EndsWith("//",StringComparison.Ordinal)) continue;
                yield return (new(match.Index,found.Length),web ? found : mail ? "mailto:"+found : "http://"+found);
            }
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        internal PdfLink ReadLink(Dict d,PdfTarget? target)
        {
            var map = page.Transform;
            var bounds = file.Rectangle(d.Get("Rect")) is [var x,var y,var r,var t] ? Box(map,x,y,r,t) : new(0,0,0,0);
            var corners = file.Numbers(d.Get("QuadPoints"));
            var pen = Border(d,0xff000000);
            double unit = UnitOf(map);
            return new(corners.Length >= 8 && corners.Length%8 == 0
                ? Quads(corners).Select(q => new PdfQuad(Place(map,q.TopLeft.X,q.TopLeft.Y),Place(map,q.TopRight.X,q.TopRight.Y),Place(map,q.Left.X,q.Left.Y),Place(map,q.Right.X,q.Right.Y))).ToArray()
                : [PdfQuad.Of(bounds)],target)
            {
                Description = file.Text(d.Get("Contents")).ReplaceLineEndings("\n"), Width = Tidy((pen?.Width ?? 0)*unit), Color = AnnotationColor(d.Get("C")) & 0xffffff,
                Dashes = pen is { Dash:{ Length:>0 } dash } ? dash.Select(n => Tidy(n*unit)).ToArray() : null, Bounds = bounds,
                Effect = file.Name(d.Get("H")) switch { "N" => PdfLinkEffect.None, "O" => PdfLinkEffect.Outline, "P" => PdfLinkEffect.Push, _ => PdfLinkEffect.Invert }
            };
        }
    }

    sealed partial class AnnotationWriter
    {
        /// <summary>12.5.6.5. The entries that express a link, without its target.</summary>
        /// <param name="before">The link as it is stored. What stays does not have to be right.</param>
        internal Dict Stored(PdfLink link,PdfLink? before = null)
        {
            if (link.Areas is not { Count:>0 and <= 10_000 } areas || !areas.All(Extended) && before?.Areas.SequenceEqual(areas) != true)
                throw new ArgumentException("Expected an area on the page for a link.",nameof(link));
            if ((link.Width is not (>= 0 and <= 1000) || link.Color > 0xffffff || !Enum.IsDefined(link.Effect) ||
                link.Dashes is { } gaps && (gaps.Count > 64 || !gaps.All(g => g is >= 0 and <= 10_000) || gaps.Count != 0 && !gaps.Any(g => g > 0))) &&
                !(before != null && (link.Width,link.Color,link.Effect) == (before.Width,before.Color,before.Effect) && (link.Dashes ?? []).SequenceEqual(before.Dashes ?? [])))
                throw new ArgumentException("Invalid frame of a link.",nameof(link));
            if ((link.Description == null || link.Description.Length > 1_000_000 || link.Description.Contains('\0')) && link.Description != before?.Description)
                throw new ArgumentException("Invalid description of a link.",nameof(link));
            var d = new Dict { ["Subtype"] = "Link",["Rect"] = Boxed(Box(Around(areas.SelectMany(Corners)))) };
            bool upright = areas.Count == 1 && Corners(areas[0]).Zip(Corners(areas[0].Bounds)).All(p => Math.Abs(p.First.X-p.Second.X) < .01 && Math.Abs(p.First.Y-p.Second.Y) < .01);
            if (!upright) d["QuadPoints"] = Areas(areas);
            d["Border"] = link.Dashes is { Count:>0 } dashes && link.Width > 0 ? new object[] { 0d,0d,Length(link.Width),Boxed(dashes.Select(Length)) } : Boxed([0,0,Length(link.Width)]);
            if (link.Color is uint color) d["C"] = Rgb(color);
            if (link.Effect != PdfLinkEffect.Invert) d["H"] = link.Effect switch { PdfLinkEffect.None => "N", PdfLinkEffect.Outline => "O", _ => "P" };
            if (link.Description!.Length != 0) d["Contents"] = Said(link.Description);
            return d;
        }
    }
}
