using System.Text;
using FreeSlate.Html;
using FreeSlate.Text;
using Letter = FreeSlate.Pdf.PageReading.Letter;
using Line = FreeSlate.Pdf.PageReading.Line;
using Paragraph = FreeSlate.Pdf.PageReading.Paragraph;

namespace FreeSlate.Pdf;

/// <summary>Changes the text of a page in the programs that show it. What stands below a paragraph that gets longer or shorter
/// moves with its end, and so do the lines, boxes and pictures that belong to the text.</summary>
sealed class TextRewriting
{
    const double Least = .5;

    readonly ContentEditor editor;
    readonly PageReading reading;
    readonly Typesetter setter;
    readonly CancellationToken token;
    readonly Dictionary<ContentTrace.Mark,ContentTrace.Run> runs = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<ContentTrace.TextMark,ShownString> strings = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<Paragraph,ParagraphSetting> settings = [];
    readonly Dictionary<Line,double> down = [];
    /// <summary>Letters that go somewhere else by themselves, or away.</summary>
    readonly Dictionary<Letter,Matrix?> placed = [];
    IReadOnlySet<ContentTrace.Mark>? done;
    readonly ClipRoom clips;

    readonly CodeNames names;

    internal TextRewriting(ContentEditor editor,PageReading reading,Typesetter setter,CodeNames names,CancellationToken token)
    {
        (this.editor,this.reading,this.setter,this.names,this.token,clips) = (editor,reading,setter,names,token,new(editor));
        foreach (var run in editor.Trace.Runs)
            foreach (var mark in run.Marks) runs[mark] = run;
    }

    /// <summary>Change some paragraphs.</summary>
    /// <param name="wrap">Whether their lines are broken anew. Otherwise only what follows in the same line moves.</param>
    internal void Change(IEnumerable<(Paragraph Paragraph,IReadOnlyList<TextEdit> Edits)> changes,bool wrap)
    {
        foreach (var (paragraph,edits) in changes) settings.Add(paragraph,new(reading,paragraph,setter,edits));
        // From top to bottom, because each of them moves those below it.
        foreach (var setting in settings.Values.OrderByDescending(s => s.Paragraph.Lines[0].Level))
        {
            token.ThrowIfCancellationRequested();
            var followers = wrap ? Followers(setting.Paragraph) : [];
            Fit(setting,followers,wrap);
            if (setting.Growth == 0) continue;
            foreach (var line in followers) down[line] = down.GetValueOrDefault(line)+setting.Growth;
        }
        foreach (var setting in settings.Values) Apply(setting);
        foreach (var (line,way) in down)
            if (way != 0 && !settings.ContainsKey(line.Owner))
                foreach (var letter in line.Letters)
                {
                    var (x,y) = line.At(letter.Along,line.Across(letter.X,letter.Y)-way);
                    Move(letter,x,y,1);
                    if (!letter.Blank) Need(letter.Mark,letter,Band(line,letter.From,letter.To,line.Level-way,1));
                }
        Surroundings();
    }

    internal ClipRoom Clips => clips;

    /// <summary>Take letters to another place of the page, with the lines and boxes that are drawn for them.</summary>
    /// <param name="change">Where they go, or null to take them away.</param>
    /// <param name="done">What has been taken there already.</param>
    internal void Place(IEnumerable<Letter> letters,Matrix? change,IReadOnlySet<ContentTrace.Mark> done)
    {
        this.done = done;
        foreach (var letter in letters)
        {
            token.ThrowIfCancellationRequested();
            placed[letter] = change;
            foreach (var (mark,index) in (letter.Twins ?? []).Prepend((letter.Mark,letter.Index)))
            {
                if (done.Contains(mark)) continue;
                Of(mark).Letters[index] = change;
                if (change is { } way && !letter.Blank) clips.Need(mark,ContentTrace.Mapped(way,Band(letter.Line,letter.From,letter.To,letter.Line.Level,1)));
            }
        }
        Surroundings();
    }

    /// <summary>Take single letters away and nothing else.</summary>
    internal void Take(IEnumerable<(ContentTrace.TextMark Mark,int Index)> letters)
    {
        foreach (var (mark,index) in letters) Of(mark).Letters[index] = null;
    }

    // Letters become smaller if there is no room for them otherwise.
    void Fit(ParagraphSetting setting,List<Line> followers,bool wrap)
    {
        for (double scale = 1; scale >= Least-1e-9; scale -= .025)
        {
            setting.Set(Math.Round(scale,3),wrap);
            if (!wrap || setting.Rows.Count == 0) return;
            if (!setting.Overfull && (setting.Growth <= 0 || setting.Growth <= Free(setting,followers)+.02*setting.Paragraph.Lines[0].Size)) return;
        }
        throw new InvalidOperationException("The text does not have room on its page, not even at half its size: "+Beginning(setting.Said));

        static string Beginning(string text) => text.Length > 60 ? text[..60]+"…" : text;
    }

    // How far the end of a paragraph and everything that follows it can move down.
    double Free(ParagraphSetting setting,List<Line> followers)
    {
        var moving = followers.ToHashSet();
        var own = setting.Paragraph.Lines;
        double free = reading.Room(own[^1],setting.Rows.Min(r => r.From),setting.Rows.Max(r => r.To),l => moving.Contains(l) || own.Contains(l),l => down.GetValueOrDefault(l));
        foreach (var line in followers) free = Math.Min(free,reading.Room(line,line.From,line.To,l => moving.Contains(l) || own.Contains(l),l => down.GetValueOrDefault(l)));
        return free;
    }

    // The lines that stand below a paragraph as a part of the same text.
    List<Line> Followers(Paragraph paragraph)
    {
        var result = new List<Line>();
        var seen = new HashSet<Paragraph> { paragraph };
        for (var (above,next) = (paragraph,paragraph.Below); next != null && seen.Add(next); (above,next) = (next,next.Below))
        {
            if (reading.Parted(above,next,out var labels)) break;
            result.AddRange(next.Lines);
            result.AddRange(labels.Where(l => seen.Add(l.Owner)));
        }
        return result;
    }

    // Letters.

    ShownString Of(ContentTrace.TextMark mark) => strings.TryGetValue(mark,out var known) ? known : strings[mark] = new(mark);

    static Matrix Change(Letter letter,double x,double y,double scale) => Matrix.Translate(x,y).Then(Matrix.Scale(scale,scale)).Then(Matrix.Translate(-letter.X,-letter.Y));

    void Move(Letter letter,double x,double y,double scale)
    {
        if (scale == 1 && Math.Abs(x-letter.X) < 1e-4 && Math.Abs(y-letter.Y) < 1e-4) return;
        Set(letter,Change(letter,x,y,scale));
    }

    // Where letters of a line stand on the page.
    static (double X,double Y,double R,double T) Band(Line line,double from,double to,double level,double scale)
    {
        var (a,b) = (line.At(from,level+line.Below*scale),line.At(to,level+line.Above*scale));
        return (Math.Min(a.X,b.X),Math.Min(a.Y,b.Y),Math.Max(a.X,b.X),Math.Max(a.Y,b.Y));
    }

    void Need(ContentTrace.TextMark mark,Letter model,(double X,double Y,double R,double T) box)
    {
        clips.Need(mark,box);
        foreach (var (twin,_) in model.Twins ?? []) clips.Need(twin,box);
    }

    void Set(Letter letter,Matrix? change)
    {
        Of(letter.Mark).Letters[letter.Index] = change;
        foreach (var (mark,index) in letter.Twins ?? []) Of(mark).Letters[index] = change;
    }

    void Apply(ParagraphSetting setting)
    {
        var first = setting.Paragraph.Lines[0];
        double way = down.GetValueOrDefault(first);
        var kept = new HashSet<Letter>();
        var open = new List<ParagraphSetting.Atom>();
        double end = 0, begin = 0;
        foreach (var atom in setting.Atoms)
        {
            if (!atom.Shown || atom.Break) continue;
            if (atom.Kind is ParagraphSetting.Kind.Letter or ParagraphSetting.Kind.Word)
                Need(atom.Own ? atom.Model.Mark : atom.Into.Mark,atom.Model,Band(first,atom.At,atom.At+atom.Reach*setting.Scale,setting.Rows[atom.Row].Level-way,setting.Scale));
            if (atom.Format != null)
            {
                // Words that follow each other are written together.
                bool turned = (atom.Level & 1) != 0;
                double wide = atom.Width*setting.Scale;
                if (open.Count != 0 && (atom.Row != open[^1].Row || atom.Format != open[^1].Format || atom.Into != open[^1].Into || atom.Level != open[^1].Level || Math.Abs(turned ? atom.At+wide-begin : atom.At-end) > .02)) Flush();
                open.Add(atom);
                (begin,end) = (atom.At,atom.At+wide);
                continue;
            }
            Flush();
            var (x,y) = Place(atom);
            if (atom.Own)
            {
                kept.Add(atom.Model);
                Move(atom.Model,x,y,atom.Scale*setting.Scale);
                if (atom.Look?.Color is not uint color) continue;
                Of(atom.Model.Mark).Colors[atom.Model.Index] = color;
                // A shadow keeps its color.
                foreach (var (mark,index) in atom.Model.Twins ?? [])
                    if (Painted(mark) == Painted(atom.Model.Mark)) Of(mark).Colors[index] = color;
            }
            else if (atom.Codes != null)
            {
                Coded(atom.Into.Mark,atom.Model.Index,atom.Into.Index);
                foreach (var (mark,index) in atom.Model.Twins ?? [])
                    if (mark.Font == atom.Model.Mark.Font && mark.Size == atom.Model.Mark.Size) Coded(mark,index,index+atom.Into.Index-atom.Model.Index);

                void Coded(ContentTrace.TextMark mark,int letter,int before) => Of(mark).Add(before,new CodedLetters(atom.Codes,
                    mark.Ctm.Invert().Then(Change(atom.Model,x,y,atom.Scale*setting.Scale)).Then(mark.Ctm).Then(ShownString.Pens(mark)[letter]),atom.Look?.Color));
            }
        }
        Flush();
        foreach (var line in setting.Paragraph.Lines)
            foreach (var letter in line.Letters)
                if (!kept.Contains(letter)) Set(letter,null);
        Decorate(setting,way);

        (double X,double Y) Place(ParagraphSetting.Atom atom)
        {
            var (model,line) = (atom.Model,atom.Model.Line);
            return first.At(atom.At,setting.Rows[atom.Row].Level-way+(line.Across(model.X,model.Y)-line.Level)*setting.Scale);
        }

        void Flush()
        {
            if (open.Count == 0) return;
            // What is read from right to left begins on the left with its last word.
            bool turned = (open[0].Level & 1) != 0;
            // The width of a space at the end of a line does not count.
            while (turned && open.Count > 1 && open[^1].Kind == ParagraphSetting.Kind.Gap) open.RemoveAt(open.Count-1);
            var atom = open[turned ? ^1 : 0];
            string text = string.Concat(open.Select(a => a.Text));
            open.Clear();
            if (string.IsNullOrWhiteSpace(text)) return;
            var format = atom.Format! with { Size = atom.Format.Size*setting.Scale };
            var layout = setter.Layout(text,format,1e6,wrap:false,turned);
            var frame = Frame(atom.Model,Place(atom),layout.Lines[0].Baseline);
            Typed(atom.Into.Mark,atom.Into.Index,frame,atom.Look?.Color);
            foreach (var (mark,index) in atom.Model.Twins ?? [])
                if (mark.Letters[index].Place is var place && double.Hypot(place.E-atom.Model.Traced.Place.E,place.F-atom.Model.Traced.Place.F) > .01)
                    Typed(mark,index+atom.Into.Index-atom.Model.Index,Matrix.Translate((place.E-atom.Model.Traced.Place.E)*setting.Scale,(place.F-atom.Model.Traced.Place.F)*setting.Scale).Then(frame),
                        Painted(mark) == Painted(atom.Model.Mark) ? atom.Look?.Color : null);

            void Typed(ContentTrace.TextMark mark,int before,Matrix place,uint? color) => Of(mark).Add(before,new SetLetters(layout,format,mark.Ctm.Invert().Then(place),
                color ?? ((mark.Mode & 3) == 1 ? Painted(mark) : null)));
        }

        static uint Painted(ContentTrace.TextMark mark) => (((mark.Mode & 3) == 1 ? mark.Strokes : mark.Fills)?.Color ?? 0) & 0xffffff;
    }

    /// <summary>From the area of a text, whose origin is its upper left corner, to the page.</summary>
    /// <param name="at">Where its first line begins.</param>
    static Matrix Frame(Letter model,(double X,double Y) at,double baseline)
    {
        var place = model.Traced.Place;
        double wide = double.Hypot(place.A,place.B), stretch = ParagraphSetting.Stretch(model);
        var (x,y) = wide > 0 ? (place.A/wide,place.B/wide) : (1,0);
        // Upwards from the line. On a page that is not seen in a mirror this is to the left of its direction.
        var (upX,upY) = place.A*place.D-place.B*place.C > 0 ? (-y,x) : (y,-x);
        return new(x*stretch,y*stretch,-upX,-upY,at.X+upX*baseline,at.Y+upY*baseline);
    }

    // Lines below letters and through them.

    readonly List<(ContentTrace.TextMark Mark,string Program)> drawn = [];

    void Decorate(ParagraphSetting setting,double way)
    {
        var first = setting.Paragraph.Lines[0];
        foreach (bool below in new[] { true,false })
            foreach (var group in setting.Atoms.Where(a => a.Shown && (below ? a.Look?.Underline : a.Look?.StrikeOut) == true && a.Kind is ParagraphSetting.Kind.Letter or ParagraphSetting.Kind.Word)
                .GroupBy(a => (a.Look,a.Model.Style)).ToArray())
            {
                var members = group.ToHashSet();
                var model = group.First().Model;
                double size = (group.Key.Look!.Size ?? model.Size)*setting.Scale, thick = Math.Max(.05*size,.3), level = below ? -.13*size : .26*size;
                uint color = group.Key.Look.Color ?? model.Style.Color & 0xffffff;
                foreach (var (row,from,to) in setting.Extents(members.Contains))
                {
                    var back = model.Mark.Ctm.Invert();
                    double at = row.Level-way+level;
                    var corners = new[] { first.At(from,at+thick/2),first.At(to,at+thick/2),first.At(to,at-thick/2),first.At(from,at-thick/2) }.Select(back.Map).ToArray();
                    var program = new StringBuilder("q ").Append(PageOverlay.Numbers((color >> 16 & 255)/255d,(color >> 8 & 255)/255d,(color & 255)/255d)).Append(" rg\n");
                    for (int i = 0; i < 4; i++) program.Append(PageOverlay.Numbers(corners[i].X,corners[i].Y)).Append(i == 0 ? " m " : " l ");
                    drawn.Add((model.Mark,program.Append("h f Q\n").ToString()));
                }
            }
    }

    // Everything else.

    // What is drawn for letters, like the line below a link, gets as long as they are now. What lies between lines that move goes with them.
    void Surroundings()
    {
        if (settings.Count+placed.Count == 0) return;
        var changed = settings.Values.SelectMany(s => s.Paragraph.Lines).Concat(placed.Keys.Select(l => l.Line).Distinct()).ToArray();
        foreach (var run in editor.Trace.Runs)
        {
            if (PageSight.Apart(run) || editor.Trace.IsLeft(run)) continue;
            foreach (var mark in run.Marks)
            {
                if (done?.Contains(mark) == true) continue;
                if (mark is ContentTrace.PathMark { Clip:null } path && (path.Fill || path.Stroke)) Path(run,path,changed);
                else if (mark is ContentTrace.ImageMark image && Carried(ContentTrace.Mapped(image.Ctm,(0,0,1,1))) is double way && way != 0)
                {
                    var edit = editor.Of(run);
                    int index = edit.IndexOf(image.At);
                    var line = down.Keys.First();
                    var (x,y) = line.At(0,-way);
                    clips.Need(image,ContentTrace.Mapped(Matrix.Translate(x,y),ContentTrace.Mapped(image.Ctm,(0,0,1,1))));
                    edit.Replace(index,"q "+PageOverlay.Numbers(image.Ctm.Invert().Then(Matrix.Translate(x,y)).Then(image.Ctm))+" cm "+edit.Text(index).TrimEnd()+"\nQ\n");
                }
            }
        }
    }

    // How far something moves because it lies between lines that do.
    double? Carried((double X,double Y,double R,double T) box)
    {
        double? way = null;
        double nearest = double.MaxValue;
        foreach (var (line,by) in down)
        {
            if (by == 0) continue;
            var (from,to,low,high) = Spans(line,box);
            double size = line.Size;
            if (from < line.From-3*size || to > Math.Max(line.To,line.Owner.Right)+3*size) continue;
            // Within the height of the line, or between it and the next one that moves as well.
            double distance = Math.Max(0,Math.Max(low-(line.Level+line.Above+.6*size),line.Level+line.Below-.35*size-high));
            if (high > line.Level+line.Above+.6*size || low < line.Level+line.Below-.35*size)
            {
                if (!down.Any(d => d.Value != 0 && d.Key != line && Math.Abs(d.Key.Level-line.Level) < 3*size && low >= Math.Min(d.Key.Level,line.Level)-.35*size && high <= Math.Max(d.Key.Level,line.Level)+size)) continue;
            }
            if (distance < nearest) (nearest,way) = (distance,by);
        }
        return way;
    }

    static (double From,double To,double Low,double High) Spans(Line line,(double X,double Y,double R,double T) box)
    {
        var corners = ContentTrace.Corners(box);
        return (corners.Min(c => line.Along(c.X,c.Y)),corners.Max(c => line.Along(c.X,c.Y)),corners.Min(c => line.Across(c.X,c.Y)),corners.Max(c => line.Across(c.X,c.Y)));
    }

    void Path(ContentTrace.Run run,ContentTrace.PathMark mark,Line[] changed)
    {
        if (mark.Figures > 5000) return;
        var whole = ContentTrace.Mapped(mark.Ctm,mark.Box);
        if (!changed.Any(l => Near(l,whole)) && !down.Any(d => d.Value != 0 && Near(d.Key,whole))) return;
        var edit = editor.Of(run);
        int index = edit.IndexOf(mark.At);
        if (edit.IsReplaced(index)) return;
        var (places,figures) = AreaRemoval.Made(edit.Operations,index);
        var result = new List<PathFigure>();
        bool any = false;
        foreach (var figure in figures)
        {
            var box = ContentTrace.Mapped(mark.Ctm,figure.Box);
            var moves = Moves(box,mark);
            if (moves == null)
            {
                result.Add(figure);
                continue;
            }
            any = true;
            foreach (var move in moves)
            {
                result.Add(Mapped(figure,mark.Ctm.Invert().Then(move).Then(mark.Ctm)));
                clips.Need(mark,ContentTrace.Mapped(move,box));
            }
        }
        if (!any) return;
        var program = new StringBuilder();
        PathCutting.Append(program,result);
        if (result.Count != 0) program.Append(edit.Operations[index].Name switch { "s" => "S", "b" => "B", "b*" => "B*", var name => name });
        foreach (int place in places) edit.Remove(place);
        edit.Replace(index,program.ToString());

        static bool Near(Line line,(double X,double Y,double R,double T) box)
        {
            var (x,y,r,t) = line.Box;
            double far = 3*line.Size;
            return PathFigure.Meet((x-far,y-far,r+far,t+far),box);
        }
    }

    static PathFigure Mapped(PathFigure figure,Matrix m) => figure with { Pieces = figure.Pieces.ConvertAll(p => p with { A = m.Map(p.A),B = m.Map(p.B),C = m.Map(p.C),D = m.Map(p.D) }) };

    // Where a figure goes. None if it stays.
    List<Matrix>? Moves((double X,double Y,double R,double T) box,ContentTrace.PathMark mark)
    {
        var rule = reading.Whole(mark,box) ?? new(mark,box,false);
        foreach (var line in placed.Keys.Select(l => l.Line).Distinct())
        {
            if (!PageReading.Underlines(rule,line)) continue;
            var (from,to,_,_) = Spans(line,rule.Box);
            var above = line.Letters.Where(l => !l.Blank && (l.From+l.To)/2 > from && (l.From+l.To)/2 < to).ToArray();
            if (above.Length == 0 || !above.All(placed.ContainsKey)) continue;
            return placed[above[0]] is { } way ? [way] : [];
        }
        foreach (var setting in settings.Values)
            foreach (var line in setting.Paragraph.Lines)
            {
                if (!PageReading.Underlines(rule,line)) continue;
                var (from,to,low,high) = Spans(line,rule.Box);
                var letters = line.Letters.Where(l => (l.From+l.To)/2 > from && (l.From+l.To)/2 < to).ToHashSet();
                var written = letters.Where(l => !l.Blank).ToArray();
                if (written.Length == 0) continue;
                double before = written.Min(l => l.From)-from, after = to-written.Max(l => l.To), way = down.GetValueOrDefault(line), middle = (low+high)/2-line.Level;
                bool thin = high-low < .25*line.Size, below = thin && middle < .1*line.Size, through = thin && !below;
                var result = new List<Matrix>();
                foreach (var (row,start,end) in setting.Extents(a => letters.Contains(a.Model) && !(below && a.Look?.Underline == false) && !(through && a.Look?.StrikeOut == false)))
                {
                    double wide = (end+after*setting.Scale-start+before*setting.Scale)/Math.Max(1e-6,to-from), shift = start-before*setting.Scale-from*wide;
                    double lift = row.Level-way-line.Level*setting.Scale;
                    var turn = new Matrix(line.X,line.Y,line.Y,-line.X,0,0);
                    if (rule.Pieces is { } pieces)
                    {
                        // Its dashes stay as they are. If the line gets longer it begins once more.
                        var (left,right,_,_) = Spans(line,box);
                        var second = Spans(line,pieces[1].Box);
                        var first = Spans(line,pieces[0].Box);
                        double again = (to-from+Math.Max(second.From-first.To,first.From-second.To))*setting.Scale, last = end+after*setting.Scale;
                        for (double at = start-before*setting.Scale+(left-from)*setting.Scale; at+.5*(right-left)*setting.Scale < last && result.Count < 1000; at += again)
                            result.Add(turn.Then(new(setting.Scale,0,0,setting.Scale,at-left*setting.Scale,lift)).Then(turn.Invert()));
                    }
                    // Along the line it is stretched, across it moves with its letters.
                    else result.Add(turn.Then(new(wide,0,0,setting.Scale,shift,lift)).Then(turn.Invert()));
                }
                if (result is [var only] && Still(only,box)) return null;
                return result;
            }
        if (Carried(box) is not double carried || carried == 0) return null;
        var (x,y) = down.Keys.First().At(0,-carried);
        return [Matrix.Translate(x,y)];

        static bool Still(Matrix m,(double X,double Y,double R,double T) box) => ContentTrace.Corners(box).All(c => m.Map(c) is var (x,y) && Math.Abs(x-c.X)+Math.Abs(y-c.Y) < .005);
    }

    /// <summary>Write the programs anew that have shown the text.</summary>
    internal void Write()
    {
        foreach (var group in strings.Values.Where(s => s.Changed).GroupBy(s => (Run:runs[s.Mark],s.Mark.At)))
        {
            token.ThrowIfCancellationRequested();
            var edit = editor.Of(group.Key.Run);
            int index = edit.IndexOf(group.Key.At);
            var parts = group.Key.Run.Marks.OfType<ContentTrace.TextMark>().Where(t => t.At == group.Key.At).ToDictionary(t => t.Part,Of);
            edit.Replace(index,new ShowWriter(edit,index,parts,setter,editor.Objects.File).Write());
            foreach (var part in group)
                foreach (var code in part.Added.Values.SelectMany(a => a).OfType<CodedLetters>().SelectMany(a => a.Letters)) names.Use(part.Mark.Font!,code.Code);
            if (group.Any(s => s.Added.Count != 0 || Array.Exists(s.Letters,l => l == null))) editor.Touch(group.Key.Run,index);
        }
        clips.Write();
        // 9.4.1. Nothing can be drawn within a text object.
        foreach (var group in drawn.GroupBy(d => runs[d.Mark]))
        {
            var edit = editor.Of(group.Key);
            foreach (var places in group.GroupBy(d => edit.Operations.FindIndex(edit.IndexOf(d.Mark.At),o => o.Name == "ET")))
            {
                if (places.Key < 0) continue;
                bool open = Marked(edit.Operations,places.Key);
                edit.Replace(places.Key,edit.Text(places.Key).TrimEnd()+"\n"+(open ? "" : "/Artifact BMC\n")+string.Concat(places.Select(p => p.Program))+(open ? "" : "EMC\n"));
            }
        }

        static bool Marked(List<ContentOperation> operations,int index)
        {
            int open = 0;
            for (int i = 0; i < index; i++) open += operations[i].Name switch { "BDC" or "BMC" => 1, "EMC" => -1, _ => 0 };
            return open > 0;
        }
    }

    // Links and marks on the text.

    /// <summary>Where something is now that has covered letters on the page.</summary>
    /// <returns>None if nothing has changed for it.</returns>
    internal IReadOnlyList<PdfQuad>? Follow(IReadOnlyList<PdfQuad> areas)
    {
        var result = new List<PdfQuad>();
        foreach (var area in areas)
        {
            var corners = new[] { (area.TopLeft.X,area.TopLeft.Y),(area.TopRight.X,area.TopRight.Y),(area.BottomRight.X,area.BottomRight.Y),(area.BottomLeft.X,area.BottomLeft.Y) };
            var letters = new Dictionary<Line,HashSet<Letter>>();
            if (ConvexArea.Around(corners) is { } shape)
                foreach (var line in settings.Keys.SelectMany(p => p.Lines).Concat(down.Keys).Distinct())
                    if (line.Letters.Where(l => shape.Outside(line.At((l.From+l.To)/2,line.Level+.3*line.Size)) < 0).ToHashSet() is var covered && covered.Any(l => !l.Blank)) letters[line] = covered;
            var found = new List<PdfQuad>();
            foreach (var group in letters.GroupBy(l => l.Key.Owner))
            {
                var all = group.SelectMany(l => l.Value).ToHashSet();
                var written = all.Where(l => !l.Blank).ToArray();
                // It stays as far away from the letters as it was, unless it goes over several lines.
                var first = group.First().Key;
                double left = 0, right = 0, above = first.Above, below = first.Below;
                if (letters.Count == 1)
                    (left,right,above,below) = (written.Min(l => l.From)-corners.Min(c => first.Along(c.X,c.Y)),corners.Max(c => first.Along(c.X,c.Y))-written.Max(l => l.To),
                        corners.Max(c => first.Across(c.X,c.Y))-first.Level,corners.Min(c => first.Across(c.X,c.Y))-first.Level);
                if (settings.TryGetValue(group.Key,out var setting))
                    foreach (var (row,from,to) in setting.Extents(a => all.Contains(a.Model))) Add(row.Level-down.GetValueOrDefault(first),from,to,setting.Scale);
                else
                    foreach (var (line,some) in group) Add(line.Level-down.GetValueOrDefault(line),some.Where(l => !l.Blank).Min(l => l.From),some.Where(l => !l.Blank).Max(l => l.To),1);

                void Add(double level,double from,double to,double scale) => found.Add(new(Corner(from-left*scale,level+above*scale),Corner(to+right*scale,level+above*scale),
                    Corner(from-left*scale,level+below*scale),Corner(to+right*scale,level+below*scale)));

                PdfPoint Corner(double along,double across) => first.At(along,across) is var (x,y) ? new(x,y) : default;
            }
            if (found.Count == 0) result.Add(area);
            else result.AddRange(found);
        }
        return result.Count == areas.Count && result.Zip(areas).All(p => Close(p.First,p.Second)) ? null : result;

        static bool Close(PdfQuad a,PdfQuad b) => new[] { (a.TopLeft,b.TopLeft),(a.TopRight,b.TopRight),(a.BottomLeft,b.BottomLeft),(a.BottomRight,b.BottomRight) }.All(p =>
            Math.Abs(p.Item1.X-p.Item2.X)+Math.Abs(p.Item1.Y-p.Item2.Y) < .05);
    }
}
