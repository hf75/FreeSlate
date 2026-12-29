using Box = (double X,double Y,double R,double T);

namespace FreeSlate.Pdf;

sealed partial class Comparing
{
    // Places.

    static Box Around(Box a,double by) => (a.X-by,a.Y-by,a.R+by,a.T+by);
    static bool Stands(Box a,Box b,double near) => Math.Abs(a.X-b.X) <= near && Math.Abs(a.Y-b.Y) <= near && Math.Abs(a.R-b.R) <= near && Math.Abs(a.T-b.T) <= near;
    static double Gap(Box a,Box b) => double.Hypot(Math.Max(0,Math.Max(a.X-b.R,b.X-a.R)),Math.Max(0,Math.Max(a.Y-b.T,b.Y-a.T)));
    static double Size(Box a) => Math.Max(0,a.R-a.X)*Math.Max(0,a.T-a.Y);

    // How much two places have in common, from 0 to 1. Thin lines count as if they were not.
    static double Shared(Box a,Box b)
    {
        (a,b) = (Around(a,1),Around(b,1));
        double both = Size(ContentTrace.Common(a,b));
        return both/(Size(a)+Size(b)-both);
    }

    // The nearest paragraphs that the other version has as well.
    static IEnumerable<ComparedWord> Beside(ComparedSheet sheet,Box box) =>
        sheet.Blocks.Where(b => !b.Running && b.Box != box).Select(b => (Word:b.Words.Find(w => w.Mate != null),Way:Gap(b.Box,box))).Where(b => b.Word != null).OrderBy(b => b.Way).Take(4).Select(b => b.Word!);

    /// <summary>Whether something is only at another place because the text around it is.</summary>
    static bool Along(ComparedSheet x,Box a,ComparedSheet y,Box b)
    {
        if (x.Mate != y)
        {
            var near = Beside(y,b).Select(w => w.Block).ToHashSet();
            return Beside(x,a).Any(w => near.Contains(w.Mate!.Block));
        }
        double dx = b.X-a.X, dy = b.Y-a.Y;
        var (low,high) = (double.MaxValue,double.MinValue);
        foreach (var word in Beside(x,a))
        {
            if (word.Mate!.Block.Sheet != y) continue;
            var (from,to) = (word.Place,word.Mate.Place);
            if (Math.Abs(to.X-from.X-dx) > 4) continue;
            (low,high) = (Math.Min(low,to.Y-from.Y),Math.Max(high,to.Y-from.Y));
        }
        return dy > low-4 && dy < high+4;
    }

    static PdfDifferencePlace Place(ComparedThing thing) => new(thing.Sheet.Number,[thing.Item.Area]) { Text = (thing.Item as PdfPictureItem)?.Description ?? "" };

    static (int,int,int) Order(ComparedThing? old,ComparedThing? now) => (now ?? old)! is var one ? (one.Sheet.Order,one.Item.Index,0) : default;

    // Pictures.

    void ComparePictures()
    {
        var (a,b) = (Shown(before),Shown(after));
        foreach (var (near,anywhere) in new[] { (true,false),(false,false),(false,true) })
        {
            var known = b.Where(t => t.Mate == null).ToLookup(t => t.Key);
            foreach (var thing in a)
                if (thing.Mate == null && known[thing.Key].Where(o => o.Mate == null && (anywhere || o.Sheet == thing.Sheet.Mate) && (!near || Stands(thing.Box,o.Box,1.5)))
                    .MinBy(o => Math.Abs(o.Sheet.Order-thing.Sheet.Order)*1e5+Math.Abs(o.Box.X-thing.Box.X)+Math.Abs(o.Box.Y-thing.Box.Y)) is { } same) Pair(thing,same);
        }
        // Programs that write a file anew often store its pictures in another way.
        int left = 400;
        foreach (var thing in a)
        {
            if (thing.Mate != null) continue;
            double shape = Shape(thing);
            foreach (var other in b.Where(o => o.Mate == null && Math.Abs(Shape(o)-shape) < .03 && Math.Abs(o.Sheet.Order-thing.Sheet.Order) < 3).OrderBy(o => Math.Abs(o.Sheet.Order-thing.Sheet.Order)*1e5+Math.Abs(o.Box.X-thing.Box.X)+Math.Abs(o.Box.Y-thing.Box.Y)).Take(4))
            {
                token.ThrowIfCancellationRequested();
                if (left-- < 0 || !thing.Alike(other)) continue;
                Pair(thing,other);
                break;
            }
        }
        foreach (var thing in a)
        {
            if (thing.Mate is not { } other) continue;
            var ((x,y,r,t),(x2,y2,r2,t2)) = (thing.Box,other.Box);
            bool sized = Math.Abs(r-x-r2+x2) > 1+.02*(r-x) || Math.Abs(t-y-t2+y2) > 1+.02*(t-y);
            if (sized) Differ(PdfDifferenceKind.Changed,thing,other);
            else if (!Stands(thing.Box,other.Box,3) && !Along(thing.Sheet,thing.Box,other.Sheet,other.Box)) Differ(PdfDifferenceKind.Moved,thing,other);
        }
        // Another picture at the same place.
        foreach (var (thing,other,_) in a.Where(t => t.Mate == null).SelectMany(t => b.Where(o => o.Mate == null && o.Sheet == t.Sheet.Mate).Select(o => (t,o,Shared(t.Box,o.Box)))).Where(p => p.Item3 > .3).OrderByDescending(p => p.Item3).ToArray())
        {
            if (thing.Mate != null || other.Mate != null) continue;
            Pair(thing,other);
            Differ(PdfDifferenceKind.Changed,thing,other);
        }
        foreach (var thing in a)
            if (thing.Mate == null) Differ(PdfDifferenceKind.Deleted,thing,null);
        foreach (var thing in b)
            if (thing.Mate == null) Differ(PdfDifferenceKind.Inserted,null,thing);

        // The text of a scanned page tells what differs. Two scans never have the same pixels.
        static List<ComparedThing> Shown(List<ComparedSheet> sheets) =>
            [.. sheets.Where(s => !s.Whole).SelectMany(s => s.Pictures.Where(t => !(s.Scanned && s.Mate?.Scanned == true && Size(t.Box) > .5*s.Width*s.Height)))];

        static double Shape(ComparedThing thing) => Math.Log(Math.Max(1,((PdfPictureItem)thing.Item).Width)/(double)Math.Max(1,((PdfPictureItem)thing.Item).Height));

        static void Pair(ComparedThing x,ComparedThing y) => (x.Mate,y.Mate) = (y,x);

        void Differ(PdfDifferenceKind kind,ComparedThing? old,ComparedThing? now) =>
            Add(new(kind,PdfComparedContent.Pictures) { Before = old == null ? null : Place(old),After = now == null ? null : Place(now) },Order(old,now));
    }

    // Drawings.

    // What stands together, like the bars of a diagram or the lines of a table.
    sealed class Group(ComparedSheet sheet)
    {
        internal readonly ComparedSheet Sheet = sheet;
        internal readonly List<ComparedThing> Things = [];
        internal Box Box = ContentTrace.Nothing;
        internal bool Done;
        /// <summary>Whether it is nothing but lines and boxes that stand upright.</summary>
        internal bool Upright = true;

        internal void Add(ComparedThing thing)
        {
            Things.Add(thing);
            Box = ContentTrace.Union(Box,thing.Box);
            Upright &= thing.Form?.Upright == true;
        }

        /// <summary>Whether it is the same one, wherever it stands.</summary>
        internal bool Alike(Group other)
        {
            if (Things.Count != other.Things.Count || Math.Abs(Box.R-Box.X-other.Box.R+other.Box.X) > 1 || Math.Abs(Box.T-Box.Y-other.Box.T+other.Box.Y) > 1) return false;
            double dx = other.Box.X-Box.X, dy = other.Box.Y-Box.Y;
            for (int i = 0; i < Things.Count; i++)
                if (!Same(Things[i],other.Things[i],dx,dy)) return false;
            return true;
        }
    }

    static bool Same(ComparedThing a,ComparedThing b,double dx = 0,double dy = 0,double near = .8)
    {
        var (one,other) = ((PdfDrawingItem)a.Item,(PdfDrawingItem)b.Item);
        return Stands((a.Box.X+dx,a.Box.Y+dy,a.Box.R+dx,a.Box.T+dy),b.Box,near) && one.Patterned == other.Patterned && Colored(one.Fill,other.Fill) && Colored(one.Line,other.Line) &&
            Math.Abs(one.LineWidth-other.LineWidth) <= .1 && (a.Form == null) == (b.Form == null) && (a.Form == null || a.Form.Alike(b.Form!));

        static bool Colored(uint? x,uint? y) => x == null ? y == null : y != null && Near(x.Value,y.Value);
    }

    void CompareDrawings()
    {
        var (a,b) = (new List<Group>(),new List<Group>());
        foreach (var (old,now) in pairs)
        {
            token.ThrowIfCancellationRequested();
            if (old != null && now != null)
            {
                // Whatever stands where it has been. Large drawings have thousands of lines.
                var known = now.Drawings.ToLookup(d => ((int)Math.Floor(d.Box.X),(int)Math.Floor(d.Box.Y)));
                foreach (var (thing,near) in new[] { .0005,.05,.8 }.SelectMany(n => old.Drawings.Where(d => d.Mate == null).Select(d => (d,n))))
                {
                    var (x,y) = ((int)Math.Floor(thing.Box.X),(int)Math.Floor(thing.Box.Y));
                    for (int i = 0; i < 9 && thing.Mate == null; i++)
                        foreach (var other in known[(x+i%3-1,y+i/3-1)])
                            if (other.Mate == null && Same(thing,other,near:near))
                            {
                                (thing.Mate,other.Mate) = (other,thing);
                                break;
                            }
                }
            }
            if (old is { Whole:false }) a.AddRange(Groups(old));
            if (now is { Whole:false }) b.AddRange(Groups(now));
        }
        foreach (var (sheet,limit) in new[] { (true,0d),(false,0d) })
            foreach (var group in a)
            {
                if (group.Done || b.Where(o => !o.Done && (!sheet || o.Sheet == group.Sheet.Mate) && group.Alike(o))
                    .MinBy(o => Math.Abs(o.Sheet.Order-group.Sheet.Order)*1e5+Math.Abs(o.Box.X-group.Box.X)+Math.Abs(o.Box.Y-group.Box.Y)) is not { } same) continue;
                group.Done = same.Done = true;
                if (!Along(group.Sheet,group.Box,same.Sheet,same.Box)) Differ(PdfDifferenceKind.Moved,group,same);
            }
        // The lines around a text grow with it, and go with it to the next page.
        foreach (var group in a) group.Done |= group.Upright && Frames(group);
        foreach (var group in b) group.Done |= group.Upright && Frames(group);
        foreach (var (old,now,_) in a.Where(g => !g.Done).SelectMany(g => b.Where(o => !o.Done && o.Sheet == g.Sheet.Mate).Select(o => (g,o,Shared(g.Box,o.Box)))).Where(p => p.Item3 > .2).OrderByDescending(p => p.Item3).ToArray())
        {
            if (old.Done || now.Done) continue;
            old.Done = now.Done = true;
            Differ(PdfDifferenceKind.Changed,old,now);
        }
        foreach (var group in a)
            if (!group.Done) Differ(PdfDifferenceKind.Deleted,group,null);
        foreach (var group in b)
            if (!group.Done) Differ(PdfDifferenceKind.Inserted,null,group);

        void Differ(PdfDifferenceKind kind,Group? old,Group? now) =>
            Add(new(kind,PdfComparedContent.Drawings) { Before = Place(old),After = Place(now) },Order(old?.Things[0],now?.Things[0]));

        static PdfDifferencePlace? Place(Group? group) =>
            group == null ? null : new(group.Sheet.Number,[group.Things.Count == 1 ? group.Things[0].Item.Area : PdfQuad.Of(new(group.Box.X,group.Box.Y,group.Box.R-group.Box.X,group.Box.T-group.Box.Y))]);

        // Whether it stands around text, or beside it, that has lines around it in the other version as well, or that is not there.
        static bool Frames(Group group)
        {
            var texts = group.Sheet.Blocks.Where(b => !b.Running && Gap(b.Box,group.Box) < 12).ToArray();
            if (texts.Length == 0) return false;
            var kept = texts.Select(t => t.Words.Find(w => w.Mate != null)?.Mate!.Block).OfType<ComparedBlock>().ToArray();
            return 2*kept.Count(k => k.Sheet.Drawings.Exists(d => d.Form?.Upright == true && Gap(d.Box,k.Box) < 14)) >= kept.Length;
        }
    }

    // Drawings that are not where they have been, together with those beside them.
    static List<Group> Groups(ComparedSheet sheet)
    {
        const double near = 3;
        var left = sheet.Drawings.FindAll(d => d.Mate == null);
        var result = new List<Group>();
        if (left.Count == 0) return result;
        if (left.Count > 20_000)
        {
            var all = new Group(sheet);
            foreach (var thing in left) all.Add(thing);
            return [all];
        }
        var index = new PlaceIndex<int>(sheet.Width,sheet.Height);
        for (int i = 0; i < left.Count; i++) index.Add(Around(left[i].Box,near/2),i);
        var known = new bool[left.Count];
        for (int i = 0; i < left.Count; i++)
        {
            if (known[i]) continue;
            var members = new List<int> { i };
            known[i] = true;
            for (int k = 0; k < members.Count; k++)
                foreach (int other in index.Near(Around(left[members[k]].Box,near/2)))
                {
                    if (known[other]) continue;
                    known[other] = true;
                    members.Add(other);
                }
            var group = new Group(sheet);
            // In the order in which they are drawn.
            foreach (int member in members.Order()) group.Add(left[member]);
            result.Add(group);
        }
        return result;
    }

    // Links.

    /// <param name="Page">The page it leads to, if it stays in the document, as the place among the pages of both versions.</param>
    sealed record Linked(ComparedSheet Sheet,PdfLink Link,string Text,string Target,int Page);

    void CompareLinks(PdfDocument old,PdfDocument now)
    {
        var (a,b) = (Links(before,old),Links(after,now));
        // Page by page first. Then text may have gone to another page, or be another one below the same target.
        Drop((x,y) => y.Sheet == x.Sheet.Mate && y.Text == x.Text);
        Drop((x,y) => y.Text == x.Text);
        Drop((x,y) => y.Sheet == x.Sheet.Mate);
        foreach (var link in a)
        {
            var other = b.Find(o => o.Sheet == link.Sheet.Mate && (link.Text.Length == 0 ? Shared(Bounds(o),Bounds(link)) > .5 : o.Text == link.Text)) ?? (link.Text.Length < 4 ? null : b.Find(o => o.Text == link.Text));
            if (other != null) b.Remove(other);
            Differ(other == null ? PdfDifferenceKind.Deleted : PdfDifferenceKind.Changed,link,other);
        }
        foreach (var link in b) Differ(PdfDifferenceKind.Inserted,null,link);

        // Forget those with the same target, or at least the same page.
        void Drop(Func<Linked,Linked,bool> same)
        {
            var (known,pages) = (b.ToLookup(l => l.Target),b.Where(l => l.Page >= 0).ToLookup(l => l.Page));
            var gone = new HashSet<Linked>(ReferenceEqualityComparer.Instance);
            foreach (var link in a)
                if (known[link.Target].Concat(pages[link.Page]).FirstOrDefault(o => !gone.Contains(o) && same(link,o)) is { } other)
                {
                    gone.Add(link);
                    gone.Add(other);
                }
            a.RemoveAll(gone.Contains);
            b.RemoveAll(gone.Contains);
        }

        static Box Bounds(Linked link) => link.Link.Areas.Select(a => a.Bounds).Aggregate(ContentTrace.Nothing,(box,b) => ContentTrace.Union(box,(b.Left,b.Top,b.Left+b.Width,b.Top+b.Height)));

        void Differ(PdfDifferenceKind kind,Linked? x,Linked? y) => Add(new(kind,PdfComparedContent.Links)
        {
            Before = x == null ? null : new(x.Sheet.Number,x.Link.Areas) { Text = Said(x.Link.Target) },After = y == null ? null : new(y.Sheet.Number,y.Link.Areas) { Text = Said(y.Link.Target) }
        },((y ?? x)!.Sheet.Order,int.MaxValue-2,(y ?? x)!.Link.Index));

        List<Linked> Links(List<ComparedSheet> sheets,PdfDocument document)
        {
            var numbers = sheets.ToDictionary(s => s.Number);
            var result = new List<Linked>();
            foreach (var sheet in sheets)
            {
                if (sheet.Whole) continue;
                foreach (var link in document.Links(sheet.Number))
                {
                    var words = new List<string>();
                    foreach (var area in link.Areas)
                        if (area.Bounds is var (x,y,w,h))
                            foreach (var block in sheet.Blocks)
                                if (Gap(block.Box,(x,y,x+w,y+h)) == 0) words.AddRange(block.Words.Where(o => o.Middle is var (mx,my) && mx > x && mx < x+w && my > y && my < y+h).Select(o => o.Key));
                    // Full stops beside a link can belong to it or not.
                    if (words.Exists(o => o.Any(char.IsLetterOrDigit))) words.RemoveAll(o => !o.Any(char.IsLetterOrDigit));
                    var goal = link.Target is PdfPageTarget { View.Page:var page } ? numbers.GetValueOrDefault(page) : null;
                    result.Add(new(sheet,link,string.Join(' ',words),goal == null ? Said(link.Target) : Goal(goal,((PdfPageTarget)link.Target!).View),goal?.Order ?? -1));
                }
            }
            return result;
        }
    }

    // A place in the document is the text that stands there, wherever that is now.
    string Goal(ComparedSheet sheet,PdfViewTarget view)
    {
        if ((view.Y ?? view.Rectangle?.Top) is double top && sheet.Blocks.Where(b => !b.Running && b.Words.Count != 0 && b.Box.T > top+3).MinBy(b => b.Box.Y)?.Words[0] is { Mate:{ } mate } word)
        {
            var one = before.Contains(sheet) ? mate : word;
            return $"#{one.Block.Sheet.Order} {one.Block.Item.Index} {one.Index}";
        }
        return $"#{sheet.Order}";
    }

    static string Said(PdfTarget? target) => target switch
    {
        PdfWebTarget web => web.Address, PdfPageTarget page => $"#{page.View.Page}", PdfFileTarget file => file.Path, PdfCommandTarget command => command.Name, PdfScriptTarget script => script.Script,
        PdfSubmitTarget submit => submit.Address, PdfOtherTarget other => other.Type, null => "", _ => target.GetType().Name["Pdf".Length..^"Target".Length]
    };

    // Comments.

    void CompareComments(PdfDocument old,PdfDocument now)
    {
        var (a,b) = (Read(before,old),Read(after,now));
        var names = b.Where(c => c.Comment.Name.Length != 0).GroupBy(c => c.Comment.Name).Where(g => g.Count() == 1).ToDictionary(g => g.Key,g => g.First());
        var left = b.ToHashSet();
        var open = new List<(ComparedSheet Sheet,PdfComment Comment)>();
        foreach (var one in a)
            if (one.Comment.Name.Length != 0 && names.TryGetValue(one.Comment.Name,out var same) && left.Remove(same)) Differ(one,same);
            else open.Add(one);
        foreach (var one in open)
        {
            var other = left.Where(o => o.Sheet == one.Sheet.Mate && Same(one.Comment,o.Comment)).Take(1).ToArray();
            if (other.Length != 0) left.Remove(other[0]);
            Differ(one,other.Length == 0 ? null : other[0]);
        }
        foreach (var one in b)
            if (left.Contains(one)) Differ(null,one);

        static List<(ComparedSheet Sheet,PdfComment Comment)> Read(List<ComparedSheet> sheets,PdfDocument document) =>
            [.. sheets.Where(s => !s.Whole).SelectMany(s => document.Comments(s.Number).Select(c => (s,c)))];

        static bool Same(PdfComment x,PdfComment y) => x.GetType() == y.GetType() && x.Text == y.Text && x.Subject == y.Subject && x.Color == y.Color && x.Hidden == y.Hidden && Math.Abs(x.Opacity-y.Opacity) < .01 &&
            Math.Abs(x.Bounds.Width-y.Bounds.Width) < 1 && Math.Abs(x.Bounds.Height-y.Bounds.Height) < 1 && (x as PdfTextMark)?.Kind == (y as PdfTextMark)?.Kind;

        void Differ((ComparedSheet Sheet,PdfComment Comment)? x,(ComparedSheet Sheet,PdfComment Comment)? y)
        {
            if (x is var (_,first) && y is var (_,second) && Same(first,second)) return;
            var one = (y ?? x)!.Value;
            Add(new(x == null ? PdfDifferenceKind.Inserted : y == null ? PdfDifferenceKind.Deleted : PdfDifferenceKind.Changed,PdfComparedContent.Comments) { Before = Place(x),After = Place(y) },(one.Sheet.Order,int.MaxValue-1,one.Comment.Index));
        }

        static PdfDifferencePlace? Place((ComparedSheet Sheet,PdfComment Comment)? one) =>
            one is not var (sheet,comment) ? null : new(sheet.Number,comment is PdfTextMark mark ? mark.Areas : [PdfQuad.Of(comment.Bounds)]) { Text = comment.Text };
    }

    // Fields.

    void CompareFields(PdfDocument old,PdfDocument now)
    {
        var (a,b) = (Read(before,old),Read(after,now));
        foreach (var (name,field) in a) Differ(name,field,b.GetValueOrDefault(name));
        foreach (var (name,field) in b)
            if (!a.ContainsKey(name)) Differ(name,null,field);

        static Dictionary<string,(ComparedSheet Sheet,List<PdfFormControl> Controls)?> Read(List<ComparedSheet> sheets,PdfDocument document)
        {
            var result = new Dictionary<string,(ComparedSheet Sheet,List<PdfFormControl> Controls)?>(StringComparer.Ordinal);
            foreach (var sheet in sheets)
                if (!sheet.Whole)
                    foreach (var control in document.FormControls(sheet.Number))
                        if (result.TryGetValue(control.Name,out var known)) known!.Value.Controls.Add(control);
                        else result[control.Name] = (sheet,[control]);
            return result;
        }

        static string Value(List<PdfFormControl> controls) => controls[0] switch
        {
            PdfTextField text => text.Value, PdfComboBox combo => combo.Value, PdfListBox list => string.Join('\n',list.Values),
            PdfCheckBox => controls.OfType<PdfCheckBox>().FirstOrDefault(c => c.Checked)?.Export ?? "Off", PdfRadioButton => controls.OfType<PdfRadioButton>().FirstOrDefault(c => c.Selected)?.Export ?? "Off",
            PdfPushButton button => button.Caption, _ => ""
        };

        void Differ(string name,(ComparedSheet Sheet,List<PdfFormControl> Controls)? x,(ComparedSheet Sheet,List<PdfFormControl> Controls)? y)
        {
            if (x is var (_,first) && y is var (_,second) && first[0].GetType() == second[0].GetType() && Value(first) == Value(second)) return;
            var one = (y ?? x)!.Value;
            Add(new(x == null ? PdfDifferenceKind.Inserted : y == null ? PdfDifferenceKind.Deleted : PdfDifferenceKind.Changed,PdfComparedContent.Fields) { Name = name,Before = Place(x),After = Place(y) },(one.Sheet.Order,int.MaxValue,one.Controls[0].Index));
        }

        static PdfDifferencePlace? Place((ComparedSheet Sheet,List<PdfFormControl> Controls)? one) =>
            one is not var (sheet,controls) ? null : new(sheet.Number,[.. controls.Where(c => c.Page == sheet.Number).Select(c => PdfQuad.Of(c.Area))]) { Text = Value(controls) };
    }
}
