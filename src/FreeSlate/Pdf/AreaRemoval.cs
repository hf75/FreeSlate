using System.Text;
using FreeSlate.Html;

namespace FreeSlate.Pdf;

/// <summary>Takes everything out of the programs of a page that they draw within some areas, also what is covered or invisible:
/// letters, parts of lines and surfaces, pixels, and what is said about them for reading aloud.</summary>
sealed class AreaRemoval
{
    // What reaches less far into an area only touches it.
    const double Touch = .1;

    readonly ContentEditor editor;
    readonly ContentTrace trace;
    readonly PdfFile.PlannedObjects objects;
    readonly IReadOnlyList<ConvexArea> areas;
    readonly CancellationToken token;
    readonly Dictionary<ContentTrace.Run,SortedSet<int>> touched = [];

    /// <param name="areas">The areas on the page as it is shown.</param>
    internal AreaRemoval(ContentEditor editor,IReadOnlyList<ConvexArea> areas,CancellationToken token)
    {
        (this.editor,this.areas,this.token) = (editor,areas,token);
        (trace,objects) = (editor.Trace,editor.Objects);
    }

    /// <summary>The content that structure elements are made of and that has lost something: the number of its parent tree entry
    /// and the one of the marked content, which is missing for a whole object.</summary>
    internal List<(int Key,int? Content)> Elements { get; } = [];

    internal void Run()
    {
        foreach (var run in trace.Runs.ToArray())
        {
            token.ThrowIfCancellationRequested();
            // A cell that shows up in several places stays. The shapes that show it are cut.
            if (Repeats(run)) continue;
            foreach (var mark in run.Marks)
                switch (mark)
                {
                    case ContentTrace.PathMark path: Path(run,path); break;
                    case ContentTrace.ImageMark image: Image(run,image); break;
                    case ContentTrace.ShadingMark shading: Shading(run,shading); break;
                    case ContentTrace.UnreadMark unread: Replace(run,editor.Of(run).IndexOf(unread.At),""); break;
                }
            Letters(run);
        }
        for (int i = trace.Runs.Count-1; i >= 0; i--)
            if (touched.TryGetValue(trace.Runs[i],out var places)) Forget(trace.Runs[i],places);
    }

    static bool Repeats(ContentTrace.Run run)
    {
        for (var at = run; at != null; at = at.Caller)
            if (at.Repeated) return true;
        return false;
    }

    void Replace(ContentTrace.Run run,int index,string text)
    {
        editor.Of(run).Replace(index,text);
        if (!touched.TryGetValue(run,out var places)) touched[run] = places = [];
        places.Add(index);
    }

    /// <summary>The areas that something on the page reaches into.</summary>
    internal static List<ConvexArea> Near((double X,double Y,double R,double T) box,IReadOnlyList<ConvexArea> areas) =>
        areas.Where(a => PathFigure.Meet(box,a.Box)).ToList();

    static (double X,double Y,double R,double T) Bounds(IEnumerable<(double X,double Y)> points)
    {
        var box = ContentTrace.Nothing;
        foreach (var (x,y) in points) box = ContentTrace.Around(box,x,y);
        return box;
    }

    // Lines.

    static bool Regular(Matrix m) => Math.Abs(m.A*m.D-m.B*m.C) is > 1e-14 and < 1e14;

    /// <summary>The part of the areas that a path reaches into, in its own space, once as they are and once without their edges.</summary>
    static List<(ConvexArea Area,ConvexArea Inner)> Around(ContentTrace.PathMark path,IReadOnlyList<ConvexArea> areas)
    {
        if (!Regular(path.Ctm)) return [];
        // 8.4.3.5. A corner of a line can reach further than its width.
        double wide = path.Stroke ? path.Width/2*Math.Max(1.5,path.Join == 0 ? Math.Min(path.Miter,10) : 1) : 0;
        var box = Bounds(ContentTrace.Corners((path.Box.X-wide,path.Box.Y-wide,path.Box.R+wide,path.Box.T+wide)).Select(path.Ctm.Map));
        var back = path.Ctm.Invert();
        var result = new List<(ConvexArea,ConvexArea)>();
        foreach (var area in Near((box.X-Touch,box.Y-Touch,box.R+Touch,box.T+Touch),areas))
            if (area.Mapped(back) is { } own) result.Add((own,(area.Without(Touch) ?? area).Mapped(back) ?? own));
        return result;
    }

    /// <summary>The operators that make the path another one draws, and its figures.</summary>
    internal static (List<int> Places,List<PathFigure> Figures) Made(List<ContentOperation> operations,int index)
    {
        int first = index;
        while (first > 0 && operations[first-1].Name is not ("S" or "s" or "f" or "F" or "f*" or "B" or "B*" or "b" or "b*" or "n")) first--;
        var places = Enumerable.Range(first,index-first).Where(i => operations[i].Name is "m" or "l" or "c" or "v" or "y" or "h" or "re" or "W" or "W*").ToList();
        IEnumerable<ContentOperation> made = places.Select(i => operations[i]);
        if (operations[index].Name is "s" or "b" or "b*") made = made.Append(new("h",0,0,[]));
        return (places,PathCutting.Figures(made));
    }

    void Path(ContentTrace.Run run,ContentTrace.PathMark path)
    {
        var near = Around(path,areas);
        if (near.Count == 0) return;
        var edit = editor.Of(run);
        int index = edit.IndexOf(path.At);
        var (places,figures) = Made(edit.Operations,index);
        if (figures.Count == 0) return;
        var program = new StringBuilder();
        bool changed = false;

        if (path.Fill)
        {
            var left = figures;
            foreach (var (area,inner) in near)
                if (PathCutting.Covers(left,inner,path.EvenOdd)) left = PathCutting.Outside(left,area);
            changed = left != figures;
            if (left.Count != 0)
            {
                PathCutting.Append(program,left);
                program.Append(path.EvenOdd ? "f*\n" : "f\n");
            }
        }
        if (path.Stroke)
        {
            double half = path.Width/2;
            var reached = near.Where(n => figures.Exists(f => PathCutting.Reaches(f,half,n.Inner))).Select(n => n.Area).ToList();
            var lines = figures.Select(f => (Figure:f,Start:0d)).ToList();
            foreach (var area in reached)
                lines = lines.SelectMany(l => PathCutting.Lines(l.Figure,half,area,path.Dash.Length != 0,out _).Select(p => (p.Figure,p.Start+l.Start))).ToList();
            changed |= reached.Count != 0;
            if (lines.Count != 0)
            {
                if (reached.Count != 0) program.Append("q\n").Append(Outside(reached,path.Ctm));
                if (path.Dash.Length != 0 && reached.Count != 0)
                    // 8.4.3.6. The pattern goes on where it was.
                    foreach (var (figure,start) in lines)
                    {
                        program.Append('[').Append(PageOverlay.Numbers(path.Dash)).Append("] ").Append(PageOverlay.Number(path.Phase+start)).Append(" d\n");
                        PathCutting.Append(program,[figure]);
                        program.Append("S\n");
                    }
                else
                {
                    PathCutting.Append(program,lines.Select(l => l.Figure));
                    program.Append("S\n");
                }
                if (reached.Count != 0) program.Append("Q\n");
            }
        }
        if (path.Clip is bool parity)
        {
            var left = figures;
            // A plain box says nothing. Other shapes can be the outline of something, and nothing in the areas is shown any more.
            if (!figures.TrueForAll(Upright))
                foreach (var (area,inner) in near)
                    if (PathCutting.Covers(left,inner,parity)) left = PathCutting.Outside(left,area);
            changed |= left != figures;
            if (left.Count != 0) PathCutting.Append(program,left);
            else program.Append(Nowhere(path.Ctm));
            program.Append(parity ? "W* n\n" : "W n\n");
        }
        if (!changed) return;
        foreach (int place in places) edit.Remove(place);
        Replace(run,index,program.ToString());
    }

    static bool Upright(PathFigure figure) => figure.Pieces.TrueForAll(p => !p.Curve && (Math.Abs(p.A.X-p.D.X) < 1e-6 || Math.Abs(p.A.Y-p.D.Y) < 1e-6));

    // 8.5.4. A clip path of everything around the areas.
    string Outside(IReadOnlyList<ConvexArea> own,Matrix ctm)
    {
        var program = new StringBuilder();
        double margin = Math.Max(editor.View.Width,editor.View.Height)+100;
        var page = ContentTrace.Corners((-margin,-margin,editor.View.Width+margin,editor.View.Height+margin)).Select(ctm.Invert().Map).ToArray();
        foreach (var area in own)
        {
            PathCutting.Append(program,[Closed(page),Closed(area.Corners)]);
            program.Append("W* n\n");
        }
        return program.ToString();
    }

    static PathFigure Closed((double X,double Y)[] corners) => new(corners.Select((c,i) => PathPiece.Line(c,corners[(i+1)%corners.Length])).ToList(),true);

    // A clip path that shows nothing: a box far away from the page.
    static string Nowhere(Matrix ctm)
    {
        if (!Regular(ctm)) return "0 0 0 0 re\n";
        var program = new StringBuilder();
        PathCutting.Append(program,[Closed(ContentTrace.Corners((-20001,-20001,-20000,-20000)).Select(ctm.Invert().Map).ToArray())]);
        return program.ToString();
    }

    // Pictures.

    static readonly ConvexArea Square = ConvexArea.Around([(0,0),(1,0),(1,1),(0,1)])!;

    void Image(ContentTrace.Run run,ContentTrace.ImageMark mark)
    {
        if (!Regular(mark.Ctm)) return;
        var back = mark.Ctm.Invert();
        double size = Math.Abs(mark.Ctm.A*mark.Ctm.D-mark.Ctm.B*mark.Ctm.C);
        var own = Near(Bounds(ContentTrace.Corners((0,0,1,1)).Select(mark.Ctm.Map)),areas).Select(a => a.Mapped(back)).OfType<ConvexArea>()
            .Where(a => Square.Shared(a)*size > 1e-4).ToList();
        if (own.Count == 0) return;
        var edit = editor.Of(run);
        int index = edit.IndexOf(mark.At);
        if (own.Exists(a => Square.Corners.All(c => a.Outside(c) <= 1e-6)))
        {
            trace.Gone.Add(mark);
            Replace(run,index,"");
            return;
        }
        var left = editor.Reader.Blanked(objects,mark.Image,run.Resources,own,mark.Ctm,out bool cut);
        string draw;
        if (left == null)
        {
            // What cannot be read could show anything.
            trace.Gone.Add(mark);
            Replace(run,index,"");
            return;
        }
        if (left == mark.Image) draw = edit.Text(index);
        else if (editor.Alone(mark.Image))
        {
            objects.Become(objects.File.ReferenceTo(mark.Image),left);
            draw = edit.Text(index);
        }
        else
        {
            trace.Gone.Add(mark);
            draw = edit.Names.Use("XObject",objects.Add(left),"Im")+" Do";
        }
        if (cut)
        {
            var program = new StringBuilder("q\n");
            foreach (var area in own)
            {
                program.Append("-1 -1 3 3 re\n");
                PathCutting.Append(program,[Closed(area.Corners)]);
                program.Append("W* n\n");
            }
            draw = program+draw+"\nQ";
        }
        if (left != mark.Image || cut) Replace(run,index,draw);
    }

    // Shadings.

    void Shading(ContentTrace.Run run,ContentTrace.ShadingMark mark)
    {
        if (!Regular(mark.Ctm)) return;
        var back = mark.Ctm.Invert();
        var edit = editor.Of(run);
        int index = edit.IndexOf(mark.At);
        if (mark.Pattern == null)
        {
            var near = Near(mark.Clip,areas);
            if (near.Count == 0) return;
            if (near.Exists(a => ContentTrace.Corners(mark.Clip).All(c => a.Outside(c) <= 1e-6)))
            {
                Replace(run,index,"");
                return;
            }
        }
        var own = areas.Select(a => a.Mapped(back)).OfType<ConvexArea>().ToList();
        var left = editor.Reader.Cut(mark.Shading,own);
        if (left != mark.Shading) trace.Gone.Add(mark);
        if (mark.Pattern != null)
        {
            if (left == mark.Shading) return;
            var pattern = ObjectPlan.Copy(mark.Pattern);
            // Without any triangle nothing is drawn. One that has no size stands for all of them.
            pattern["Shading"] = objects.Add(left ?? Empty(mark.Shading));
            var operation = edit.Operations[index];
            Replace(run,index,edit.Names.Use("Pattern",objects.Add(pattern),"P")+" "+operation.Name);
            return;
        }
        if (left == null)
        {
            Replace(run,index,"");
            return;
        }
        string draw = left == mark.Shading ? edit.Text(index) : edit.Names.Use("Shading",objects.Add(left),"Sh")+" sh";
        Replace(run,index,"q\n"+Outside(Near(mark.Clip,areas).Select(a => a.Mapped(back)).OfType<ConvexArea>().ToList(),mark.Ctm)+draw+"\nQ");
    }

    static Dict Empty(Dict shading)
    {
        var result = ObjectPlan.Copy(shading,"Length","Filter","DecodeParms","F","FFilter","FDecodeParms","DL","VerticesPerRow","Function");
        (result["ShadingType"],result["BitsPerFlag"],result["BitsPerCoordinate"],result["BitsPerComponent"]) = (4d,8d,8d,8d);
        (result["ColorSpace"],result["Decode"],result.Stream) = ("DeviceGray",new object?[] { 0d,1d,0d,1d,0d,1d },new byte[12]);
        return result;
    }

    // Text.

    /// <summary>Whether so much of a letter lies in an area, or so much of the area in it, that it belongs there. The place it has
    /// in its line counts as well, because the small letters of a word that has lost its big ones still tell what it was.</summary>
    internal static bool Belongs(ContentTrace.TextMark text,ContentTrace.Letter letter,IReadOnlyList<ConvexArea> near)
    {
        bool upright = text.Font?.Vertical != true;
        return letter.Ink is { } ink ? In(ink) || In(ContentTrace.Union(ink,upright ? (ink.X,-.2,ink.R,.8) : (0,ink.Y,1,ink.T))) : In((0,-.2,upright ? letter.Width : 1,.8));

        bool In((double X,double Y,double R,double T) box)
        {
            var corners = ContentTrace.Corners(box).Select(letter.Place.Map).ToArray();
            if (ConvexArea.Around(corners) is { } shape) return near.Any(a => a.Shared(shape) is var shared && (shared > .25*shape.Size || shared > .25*a.Size));
            var middle = (corners.Average(c => c.X),corners.Average(c => c.Y));
            return near.Any(a => a.Outside(middle) < 0);
        }
    }

    static (double X,double Y,double R,double T) Bounds(ContentTrace.TextMark text)
    {
        (double,double,double,double) cell = text.Font?.Vertical == true ? (0,-1,1,1) : (0,-.2,.1,.8);
        return Bounds(text.Letters.SelectMany(l => ContentTrace.Corners(ContentTrace.Union(l.Ink ?? (0,-.2,Math.Max(l.Width,.1),.8),cell)).Select(l.Place.Map)));
    }

    /// <summary>Whether a string without a font can stand in an area. Nobody knows how wide it is.</summary>
    static bool Lost(ContentTrace.TextMark text,IReadOnlyList<ConvexArea> areas)
    {
        var corners = ContentTrace.Corners((0,-.3*text.Size,text.Bytes.Length*text.Size,text.Size)).Select(text.Ctm.Then(text.Text).Map);
        return ConvexArea.Around(corners) is { } shape && areas.Any(a => a.Shared(shape) > 0);
    }

    void Letters(ContentTrace.Run run)
    {
        List<(int Index,bool Left,Matrix Ctm)>? clips = null;
        foreach (var shown in run.Marks.OfType<ContentTrace.TextMark>().GroupBy(t => t.At))
        {
            var parts = new Dictionary<int,(ContentTrace.TextMark Text,bool[] Gone)>();
            bool any = false, left = false;
            foreach (var text in shown)
            {
                bool[] gone;
                if (text.Font == null) gone = [Lost(text,areas)];
                else
                {
                    var near = Near(Bounds(text),areas);
                    gone = near.Count == 0 ? new bool[text.Letters.Count] : text.Letters.Select(l => Belongs(text,l,near)).ToArray();
                }
                parts[text.Part] = (text,gone);
                any |= gone.Contains(true);
                left |= text.Letters.Where((l,i) => l.Ink != null && !gone[i]).Any();
            }
            if (!any && shown.All(t => t.Mode < 4)) continue;
            var edit = editor.Of(run);
            int index = edit.IndexOf(shown.Key);
            if (shown.Any(t => t.Mode >= 4)) (clips ??= []).Add((index,left,shown.First().Ctm));
            if (any) Replace(run,index,Shown(edit,index,parts));
        }
        if (clips == null || !touched.TryGetValue(run,out var places)) return;
        // 9.3.6. The letters of a text object make a clip path at its end. Without any letter there would be none, and everything
        // would show up that was drawn through them.
        var operations = editor.Of(run).Operations;
        foreach (var body in clips.GroupBy(c => operations.FindIndex(c.Index,o => o.Name == "ET")))
            if (body.Key >= 0 && body.All(c => !c.Left) && body.Any(c => places.Contains(c.Index)))
                Replace(run,body.Key,"ET\n"+Nowhere(body.First().Ctm)+"W n");
    }

    // 9.4.3. The operator with the letters that stay. The others become one number that moves the pen as far as all of them together,
    // because the ways of single letters would tell which ones they were.
    internal static string Shown(ProgramEdit edit,int index,Dictionary<int,(ContentTrace.TextMark Text,bool[] Gone)> parts)
    {
        var operation = edit.Operations[index];
        var program = new StringBuilder();
        if (operation.Name == "\"" && operation.Operands is [double word,double letter,_])
            program.Append(PageOverlay.Number(word)).Append(" Tw ").Append(PageOverlay.Number(letter)).Append(" Tc ");
        if (operation.Name is "'" or "\"") program.Append("T* ");
        double back = 0;
        bool gap = false, some = false;
        program.Append('[');
        object?[] items = operation.Operands.LastOrDefault() is object?[] list ? list : [operation.Operands.LastOrDefault()];
        for (int i = 0; i < items.Length; i++)
        {
            if (items[i] is double number) back += number;
            if (items[i] is not byte[] bytes) continue;
            if (!parts.TryGetValue(i,out var part)) part = (null!,[]);
            if (part.Text?.Font == null)
            {
                if (part.Gone is [true]) gap = true;
                else String(bytes);
                continue;
            }
            var stay = new List<byte>();
            for (int k = 0; k < part.Gone.Length; k++)
            {
                var one = part.Text.Letters[k];
                if (!part.Gone[k])
                {
                    if (stay.Count == 0) Move();
                    stay.AddRange(bytes.AsSpan(one.At,one.Length));
                    continue;
                }
                String(stay);
                stay.Clear();
                back += one.Back;
                gap = true;
            }
            String(stay);
        }
        // How long something was that nothing follows is not to be seen on the page, so the file does not say it either.
        if (!gap || Continues(edit.Operations,index)) Move();
        if (!some && program[^1] == '[') { program.Length--; return program.ToString().TrimEnd(); }
        return program.Append("] TJ").ToString();

        void Move()
        {
            if (Math.Abs(back) >= .0005) program.Append(PageOverlay.Number(Math.Round(back,3))).Append(' ');
            back = 0;
        }

        void String(IReadOnlyCollection<byte> bytes)
        {
            if (bytes.Count == 0) return;
            Move();
            program.Append('<').Append(Convert.ToHexString(bytes.ToArray())).Append('>');
            some = true;
        }
    }

    // Whether something is shown behind an operator from where its pen has come to.
    static bool Continues(List<ContentOperation> operations,int index)
    {
        for (int i = index+1; i < operations.Count; i++)
            switch (operations[i].Name)
            {
                case "Tj" or "TJ": return true;
                case "Td" or "TD" or "Tm" or "T*" or "'" or "\"" or "ET" or "BT": return false;
            }
        return false;
    }

    /// <summary>Whether a page still has something in areas that could be read or seen, as far as its trace tells it.</summary>
    internal static ContentTrace.Mark? Left(ContentTrace trace,IReadOnlyList<ConvexArea> areas,Interpreter reader,CancellationToken token)
    {
        var inner = areas.Select(a => a.Without(3*Touch)).OfType<ConvexArea>().ToArray();
        foreach (var run in trace.Runs)
        {
            token.ThrowIfCancellationRequested();
            if (Repeats(run)) continue;
            var edit = new Lazy<ProgramEdit>(() => new(run,reader.Operations(run.Data,run.Resources,out _,token),null!));
            foreach (var mark in run.Marks)
                switch (mark)
                {
                    case ContentTrace.UnreadMark: return mark;
                    case ContentTrace.TextMark { Font:null } text when Lost(text,areas): return mark;
                    case ContentTrace.TextMark text when Near(Bounds(text),areas) is { Count:>0 } near && text.Letters.Exists(l => Belongs(text,l,near)): return mark;
                    case ContentTrace.ImageMark image when Regular(image.Ctm) && Near(Bounds(ContentTrace.Corners((0,0,1,1)).Select(image.Ctm.Map)),inner).Exists(a =>
                        ContentTrace.Corners((0,0,1,1)).All(c => a.Outside(image.Ctm.Map(c)) <= 0)): return mark;
                    case ContentTrace.PathMark path when (path.Fill || path.Stroke) && Around(path,inner) is { Count:>0 } near:
                        var (_,figures) = Made(edit.Value.Operations,edit.Value.IndexOf(path.At));
                        foreach (var (area,_) in near)
                            if (path.Fill && PathCutting.Paints(figures,area,path.EvenOdd) ||
                                path.Stroke && figures.Exists(f => { PathCutting.Lines(f,path.Width/2,area,false,out bool some); return some; })) return mark;
                        break;
                }
        }
        return null;
    }

    // 14.6. What a program says about the content around a change, and whose content it is.
    void Forget(ContentTrace.Run run,SortedSet<int> places)
    {
        var edit = editor.Of(run);
        var open = new Stack<int>();
        var around = new SortedSet<int>();
        using var next = places.GetEnumerator();
        bool more = next.MoveNext();
        for (int i = 0; i < edit.Operations.Count && more; i++)
        {
            if (edit.Operations[i].Name is "BDC" or "BMC") open.Push(i);
            else if (edit.Operations[i].Name == "EMC" && open.Count != 0) open.Pop();
            if (i != next.Current) continue;
            foreach (int begin in open) around.Add(begin);
            more = next.MoveNext();
        }
        var owner = run.Caller == null ? editor.View.Page : run.Owner!;
        int? key = objects.Natural(owner.Get("StructParents"));
        foreach (int index in around)
        {
            var operation = edit.Operations[index];
            if (operation.Name != "BDC" || operation.Operands is not [string tag,{ } raw]) continue;
            var list = objects.Dictionary(raw is string name ? edit.Names.Get("Properties",name) : raw);
            if (list == null) continue;
            if (key is int number && objects.Natural(list.Get("MCID")) is int content) Elements.Add((number,content));
            if (!Said.Any(list.ContainsKey)) continue;
            var other = ObjectPlan.Copy(list,Said);
            string text = raw is string || other.Count > 8 || !Direct(other) ? edit.Names.Use("Properties",objects.Add(other),"MC") : ProgramEdit.Written(other);
            edit.Replace(index,PdfFile.PdfName(tag)+" "+text+" BDC");
        }
        if (run.Caller == null) return;
        // 14.7.4.3. A form can be the content of an element as a whole.
        if (objects.Natural(owner.Get("StructParent")) is int whole) Elements.Add((whole,null));
        var caller = editor.Of(run.Caller);
        if (!touched.TryGetValue(run.Caller,out var above)) touched[run.Caller] = above = [];
        above.Add(caller.IndexOf(run.At));
    }

    /// <summary>What a property list or a structure element says in place of its content.</summary>
    internal static readonly string[] Said = ["ActualText","Alt","E"];

    // 14.6.2. References have to stand in the resources.
    internal static bool Direct(object? value) => value switch
    {
        Reference => false, Dict d => d.Stream == null && d.Values.All(Direct), object?[] items => items.All(Direct), _ => true
    };
}
