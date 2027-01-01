using System.Text;
using FreeSlate.Html;

namespace FreeSlate.Pdf;

/// <summary>Takes things that a page draws to another place, or away from it. The parts of a program that draw nothing else go as a
/// whole, so that everything goes with them that only concerns them: clip paths, masks and patterns.</summary>
/// <param name="chosen">The marks that go. Of a text all of its letters.</param>
sealed class ItemPlacing(ContentEditor editor,IReadOnlySet<ContentTrace.Mark> chosen,ClipRoom clips)
{
    // What an operator draws.
    [Flags] enum Drawn { Nothing = 0, Chosen = 1, Others = 2 }

    readonly record struct Piece(int First,int Last,bool Text = false);

    readonly ContentTrace trace = editor.Trace;
    readonly Dictionary<ContentTrace.Run,Drawn> forms = [];
    readonly Dictionary<ContentTrace.Run,Matrix[]> places = [];
    readonly Dictionary<(Dict Pattern,Matrix Base),Reference> patterns = [];
    ILookup<ContentTrace.Run,ContentTrace.Run> inner = null!;
    Matrix? change;

    /// <summary>The marks that have been taken care of. Letters that stand in a text with others are not among them.</summary>
    internal HashSet<ContentTrace.Mark> Done { get; } = new(ReferenceEqualityComparer.Instance);

    /// <param name="change">Where everything goes on the page, or null to take it away.</param>
    internal void Run(Matrix? change)
    {
        this.change = change;
        if (trace.Runs.Count == 0) return;
        inner = trace.Runs.Where(r => r is { Caller:not null,Kind:"Form" } && !PageSight.Apart(r)).ToLookup(r => r.Caller!);
        // Forms come behind the programs that call them.
        for (int i = trace.Runs.Count-1; i >= 0; i--)
        {
            var run = trace.Runs[i];
            if (PageSight.Apart(run)) continue;
            foreach (var mark in run.Marks) forms[run] = forms.GetValueOrDefault(run)|Of(mark);
            foreach (var form in inner[run]) forms[run] = forms.GetValueOrDefault(run)|forms.GetValueOrDefault(form);
        }
        var open = new Stack<ContentTrace.Run>([trace.Runs[0]]);
        while (open.TryPop(out var run))
            if ((forms.GetValueOrDefault(run) & Drawn.Chosen) != 0) Go(run,open);
    }

    Drawn Of(ContentTrace.Mark mark)
    {
        if (chosen.Contains(mark)) return Drawn.Chosen;
        return mark switch
        {
            ContentTrace.UnreadMark or ContentTrace.TextMark { Font:null } => Drawn.Others,
            ContentTrace.ShadingMark { Pattern:not null } => Drawn.Nothing,
            _ when editor.Rearranged => mark is ContentTrace.PathMark { Unpainted:true } ? Drawn.Nothing : Drawn.Others,
            // What nobody can see in the same part of the program goes along.
            ContentTrace.TextMark text when text.Letters.TrueForAll(l => l.Ink == null) => Drawn.Nothing,
            _ => mark.Look is { Blank:false } ? Drawn.Others : Drawn.Nothing
        };
    }

    void Go(ContentTrace.Run run,Stack<ContentTrace.Run> open)
    {
        var edit = editor.Of(run);
        var operations = edit.Operations;
        var drawn = new Drawn[operations.Count];
        var marks = run.Marks.Where(m => m is not ContentTrace.ShadingMark { Pattern:not null }).ToLookup(m => edit.IndexOf(m.At));
        var calls = inner[run].ToLookup(r => edit.IndexOf(r.At));
        foreach (var group in marks)
            foreach (var mark in group) drawn[group.Key] |= Of(mark);
        foreach (var group in calls)
            foreach (var form in group) drawn[group.Key] |= forms.GetValueOrDefault(form);

        foreach (var piece in Pieces(operations,drawn,marks))
        {
            var several = Enumerable.Range(piece.First,piece.Last-piece.First+1);
            var all = several.SelectMany(i => marks[i]).Concat(several.SelectMany(i => calls[i]).SelectMany(Everything)).ToArray();
            if (change is { } way) Move(run,edit,piece,all,way);
            else Remove(run,edit,piece,marks,calls);
            Done.UnionWith(all);
        }
        for (int i = 0; i < drawn.Length; i++)
            if (drawn[i] == (Drawn.Chosen|Drawn.Others))
                foreach (var form in calls[i]) open.Push(form);
    }

    IEnumerable<ContentTrace.Mark> Everything(ContentTrace.Run form) => form.Marks.Concat(inner[form].SelectMany(Everything));

    // The parts of a program that draw something chosen and nothing else, as large as possible.
    static List<Piece> Pieces(List<ContentOperation> operations,Drawn[] drawn,ILookup<int,ContentTrace.Mark> marks)
    {
        var pieces = new List<Piece>();
        var open = new Stack<(int At,Drawn Around,bool Text)>();
        var around = Drawn.Nothing;
        bool text = false;
        for (int i = 0; i < operations.Count; i++)
            switch (operations[i].Name)
            {
                case "BT": text = true; break;
                case "ET": text = false; break;
                case "q": open.Push((i,around,text)); around = Drawn.Nothing; break;
                case "Q" when open.TryPop(out var begin):
                    if (around == Drawn.Chosen && !begin.Text && !text)
                    {
                        while (pieces.Count != 0 && pieces[^1].First > begin.At) pieces.RemoveAt(pieces.Count-1);
                        pieces.Add(new(begin.At,i));
                    }
                    around |= begin.Around;
                    break;
                default: around |= drawn[i]; break;
            }
        // What stands outside of them goes operator by operator, text by text.
        var single = new List<Piece>();
        int next = 0;
        for (int i = 0; i < operations.Count; i++)
        {
            if (next < pieces.Count && pieces[next].First == i)
            {
                i = pieces[next++].Last;
                continue;
            }
            if (operations[i].Name == "BT")
            {
                int end = operations.FindIndex(i,o => o.Name == "ET");
                if (end < 0) end = operations.Count-1;
                var all = Drawn.Nothing;
                bool plain = operations[end].Name == "ET";
                for (int k = i; k <= end; k++)
                {
                    all |= drawn[k];
                    // 9.3.6. Letters that are a clip path concern what follows.
                    plain &= operations[k].Name is not ("q" or "Q" or "cm") && !marks[k].Any(m => m is ContentTrace.TextMark { Mode:>=4 });
                }
                if (all == Drawn.Chosen && plain) single.Add(new(i,end,true));
                i = end;
                continue;
            }
            if (drawn[i] != Drawn.Chosen || marks[i].Any(m => m is ContentTrace.TextMark)) continue;
            var (places,_) = marks[i].Any(m => m is ContentTrace.PathMark) ? AreaRemoval.Made(operations,i) : ([],null!);
            single.Add(new(places.Count == 0 ? i : places[0],i));
        }
        pieces.AddRange(single);
        return pieces;
    }

    // Away.

    void Remove(ContentTrace.Run run,ProgramEdit edit,Piece piece,ILookup<int,ContentTrace.Mark> marks,ILookup<int,ContentTrace.Run> calls)
    {
        for (int i = piece.First; i <= piece.Last; i++)
        {
            foreach (var form in calls[i]) trace.Left.Add(form);
            foreach (var mark in marks[i]) trace.Gone.Add(mark);
            if (calls[i].Any() || marks[i].Any()) editor.Touch(run,i);
        }
        var operations = edit.Operations;
        // 8.5.4. The clip path that it is as well stays.
        if (operations[piece.First].Name is not ("q" or "BT") && marks[piece.Last].Any(m => m is ContentTrace.PathMark { Clip:not null }))
        {
            edit.Replace(piece.Last,"n");
            return;
        }
        string state = piece.Text ? State(edit,piece) : "";
        for (int i = piece.First; i <= piece.Last; i++)
            if (operations[i].Name is not ("BDC" or "BMC" or "EMC" or "DP" or "MP")) edit.Remove(i);
        if (state.Length != 0) edit.Replace(piece.Last,state);
    }

    // To another place.

    void Move(ContentTrace.Run run,ProgramEdit edit,Piece piece,ContentTrace.Mark[] marks,Matrix way)
    {
        var here = Place(run,piece.First);
        if (Math.Abs(here.A*here.D-here.B*here.C) < 1e-14) return;
        var opening = new StringBuilder("q ").Append(PageOverlay.Numbers(here.Invert().Then(way).Then(here))).Append(" cm\n");
        // 8.7.4.2. A shading fills everything that the clip path leaves, and that stays here.
        if (piece.First == piece.Last && marks is [ContentTrace.ShadingMark shading])
        {
            foreach (var (x,y,first) in ContentTrace.Corners(shading.Clip).Select((c,i) => here.Invert().Map(c) is var (a,b) ? (a,b,i == 0) : default))
                opening.Append(PageOverlay.Numbers(x,y)).Append(first ? " m " : " l ");
            opening.Append("h W n\n");
        }
        Patterns(run,edit,piece,marks,way,opening);
        var closing = "Q\n";
        if (piece.Text) closing += State(edit,piece);
        // 8.5.4. What is a clip path as well still is one at its old place.
        if (edit.Operations[piece.First].Name is not ("q" or "BT") && marks is [ContentTrace.PathMark { Clip:bool parity }])
            closing += string.Join('\n',AreaRemoval.Made(edit.Operations,piece.Last).Places.Where(i => edit.Operations[i].Name is not ("W" or "W*")).Select(edit.Text))+(parity ? "\nW* n\n" : "\nW n\n");
        edit.Wrap(piece.First,piece.Last,opening.ToString(),closing);
        foreach (var mark in marks)
        {
            var box = PageSight.Place(mark);
            var cut = mark.Cut;
            // What cuts it off within the part goes with it.
            for (; cut != null && Within(cut.Run,cut.At); cut = cut.Outer) box = ContentTrace.Common(box,cut.Box);
            if (box.R > box.X && box.T > box.Y) clips.Need(mark,ContentTrace.Mapped(way,box),cut);
        }

        bool Within(ContentTrace.Run at,int place)
        {
            for (; at != run; at = at.Caller!)
                if (at.Caller == null) return false;
                else place = at.At;
            return place >= edit.Operations[piece.First].Start && place < edit.Operations[piece.Last].End;
        }
    }

    // 8.7.3.1. A pattern lies in the space of the program and not where the shape does.
    void Patterns(ContentTrace.Run run,ProgramEdit edit,Piece piece,ContentTrace.Mark[] marks,Matrix way,StringBuilder opening)
    {
        var callers = new HashSet<ContentTrace.Run>();
        for (var at = run; at != null; at = at.Caller) callers.Add(at);
        foreach (bool stroke in new[] { false,true })
        {
            var known = new HashSet<(ContentTrace.Run,int)>();
            foreach (var mark in marks)
            {
                if ((stroke ? mark.Strokes : mark.Fills) is not { Pattern: { } pattern,Value: { } value } paint || !callers.Contains(value.Run) || !known.Add(value)) continue;
                if (pattern.ExplicitCryptFilter != null || Math.Abs(paint.Base.A*paint.Base.D-paint.Base.B*paint.Base.C) < 1e-14) continue;
                var setter = editor.Of(value.Run);
                int index = setter.IndexOf(value.At);
                var operands = string.Concat(setter.Operations[index].Operands[..^1].Select(v => PageOverlay.Number(v as double? ?? 0)+" "));
                string text = operands+edit.Names.Use("Pattern",Moved(pattern,paint.Base,way),"P")+" "+setter.Operations[index].Name;
                if (value.Run == run && index >= piece.First && index <= piece.Last) edit.Replace(index,text);
                else opening.Append(value.Run == run ? "" : operands.Length == 0 ? stroke ? "/Pattern CS " : "/Pattern cs " : "").Append(text).Append('\n');
            }
        }
    }

    Reference Moved(Dict pattern,Matrix space,Matrix way)
    {
        if (patterns.TryGetValue((pattern,space),out var known)) return known;
        var copy = ObjectPlan.Copy(pattern);
        copy.Stream = pattern.Stream;
        var file = editor.Objects.File;
        var own = file.Numbers(pattern.Get("Matrix")) is { Length:6 } m ? new Matrix(m[0],m[1],m[2],m[3],m[4],m[5]) : Matrix.Identity;
        var now = space.Invert().Then(way).Then(space).Then(own);
        copy["Matrix"] = new object?[] { now.A,now.B,now.C,now.D,now.E,now.F }.Select(v => (object?)Math.Round((double)v!,8)).ToArray();
        return patterns[(pattern,space)] = editor.Objects.Add(copy);
    }

    /// <summary>From the space of a program before one of its operators to the page.</summary>
    internal Matrix Place(ContentTrace.Run run,int index)
    {
        if (!places.TryGetValue(run,out var list))
        {
            var operations = editor.Of(run).Operations;
            var file = editor.Objects.File;
            var at = run.Caller == null ? editor.View.Transform : Place(run.Caller,editor.Of(run.Caller).IndexOf(run.At))
                .Then(file.Numbers(run.Owner!.Get("Matrix")) is { Length:6 } m ? new Matrix(m[0],m[1],m[2],m[3],m[4],m[5]) : Matrix.Identity);
            var open = new Stack<Matrix>();
            places[run] = list = new Matrix[operations.Count];
            for (int i = 0; i < list.Length; i++)
            {
                list[i] = at;
                switch (operations[i].Name)
                {
                    case "q": open.Push(at); break;
                    case "Q" when open.TryPop(out var before): at = before; break;
                    case "cm":
                        var n = operations[i].Operands.Select(v => v as double? ?? 0).ToArray();
                        if (n.Length == 6) at = at.Then(new(n[0],n[1],n[2],n[3],n[4],n[5]));
                        break;
                }
            }
        }
        return list[index];
    }

    // 9.3. What a text has set for the text that follows it: the last of each kind.
    static string State(ProgramEdit edit,Piece piece)
    {
        var left = new List<(string Kind,string Text)>();
        for (int i = piece.First; i <= piece.Last; i++)
        {
            var operation = edit.Operations[i];
            switch (operation.Name)
            {
                case "g" or "rg" or "k" or "cs": Set("fill",1); break;
                case "sc" or "scn": Set("filled"); break;
                case "G" or "RG" or "K" or "CS": Set("stroke",1); break;
                case "SC" or "SCN": Set("stroked"); break;
                case "Tf" or "Tc" or "Tw" or "Tz" or "TL" or "Ts" or "Tr" or "w" or "J" or "j" or "M" or "d" or "ri" or "i": Set(operation.Name); break;
                case "gs": left.Add(("gs",edit.Text(i))); break;
                case "TD" when operation.Operands is [_,double down]: Put("TL",PageOverlay.Number(-down)+" TL"); break;
                case "\"" when operation.Operands is [double word,double letter,_]:
                    Put("Tw",PageOverlay.Number(word)+" Tw");
                    Put("Tc",PageOverlay.Number(letter)+" Tc");
                    break;
            }

            void Set(string kind,int space = 0)
            {
                // A color space takes back the color that was chosen before.
                if (space != 0) left.RemoveAll(l => l.Kind == (kind == "fill" ? "filled" : "stroked"));
                Put(kind,edit.Text(i));
            }

            void Put(string kind,string text)
            {
                left.RemoveAll(l => l.Kind == kind);
                left.Add((kind,text));
            }
        }
        return left.Count == 0 ? "" : string.Join('\n',left.Select(l => l.Text.Trim()))+"\n";
    }
}
