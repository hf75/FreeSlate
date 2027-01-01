using System.Collections.Immutable;
using System.Text;

namespace FreeSlate.Pdf;

/// <summary>A program of which some operators are replaced. Everything between them stays as it is written.</summary>
sealed class ProgramEdit(ContentTrace.Run run,List<ContentOperation> operations,ResourceNames names)
{
    readonly Dictionary<int,string> replaced = [], before = [], behind = [];

    internal ContentTrace.Run Run => run;
    internal List<ContentOperation> Operations => operations;
    internal ResourceNames Names => names;
    internal bool Changed => replaced.Count+before.Count+behind.Count != 0;

    /// <summary>7.2.4. Whether anything is written between the operators that no program reads.</summary>
    internal bool Commented
    {
        get
        {
            int at = 0;
            foreach (var operation in operations)
            {
                if (run.Data.AsSpan(at..operation.Start).IndexOfAnyExcept("\0\t\n\f\r "u8) >= 0) return true;
                at = operation.End;
            }
            return run.Data.AsSpan(at).IndexOfAnyExcept("\0\t\n\f\r "u8) >= 0;
        }
    }

    /// <summary>The operator that stands at a place of the program.</summary>
    internal int IndexOf(int at)
    {
        int low = 0, high = operations.Count;
        while (low < high)
        {
            int middle = (low+high)/2;
            if (operations[middle].End <= at) low = middle+1;
            else high = middle;
        }
        return low < operations.Count && operations[low].Start <= at ? low : throw new InvalidDataException("PDF content operator not found.");
    }

    internal bool IsReplaced(int index) => replaced.ContainsKey(index);

    /// <summary>What stands for an operator now.</summary>
    internal string Text(int index) => replaced.TryGetValue(index,out var text) ? text :
        Encoding.Latin1.GetString(run.Data,operations[index].Start,operations[index].End-operations[index].Start);

    internal void Replace(int index,string text) => replaced[index] = text;

    internal void Remove(int index) => replaced[index] = "";

    /// <summary>Whether some of the operators are not there any more.</summary>
    internal bool Shorter => replaced.Values.Any(t => t.Length == 0);

    /// <summary>Write something around some operators, whatever becomes of them. What comes later stands around what was there before.</summary>
    internal void Wrap(int first,int last,string opening,string closing)
    {
        before[first] = opening.TrimEnd()+"\n"+before.GetValueOrDefault(first);
        behind[last] = behind.GetValueOrDefault(last)+closing.TrimEnd()+"\n";
    }

    internal byte[] Build()
    {
        var result = new MemoryStream(run.Data.Length);
        int at = 0;
        bool nothing = false;
        for (int i = 0; i < operations.Count; i++)
        {
            var operation = operations[i];
            Between(at,operation.Start);
            at = operation.End;
            if (before.TryGetValue(i,out var opening)) Line(opening);
            if (replaced.TryGetValue(i,out var text))
            {
                if (text.Length != 0) Line(text);
            }
            else if (operation.Image != null || !run.Data.AsSpan(operation.Start..operation.End).Contains((byte)'%')) result.Write(run.Data.AsSpan(operation.Start..operation.End));
            else result.Write(Encoding.Latin1.GetBytes(string.Concat(operation.Operands.Select(o => Written(o)+" "))+operation.Name));
            if (behind.TryGetValue(i,out var closing)) Line(closing);
            nothing = replaced.TryGetValue(i,out text) && text.Length == 0;
        }
        Between(at,run.Data.Length);
        return result.ToArray();

        void Line(string text)
        {
            if (result.Length != 0) result.WriteByte(10);
            result.Write(Encoding.Latin1.GetBytes(text));
            if (text[^1] != '\n') result.WriteByte(10);
        }

        // 7.2.4. Comments could say what is no longer there.
        void Between(int from,int to)
        {
            var gap = run.Data.AsSpan(from..to);
            // One space is enough around something that is not there any more.
            if (nothing && (result.Length == 0 || White(result.GetBuffer()[(int)result.Length-1]))) return;
            if (gap.IndexOfAnyExcept("\0\t\n\f\r "u8) < 0) result.Write(gap);
            else result.WriteByte(10);
        }
    }

    /// <summary>An operand as a program has it.</summary>
    internal static string Written(object? operand)
    {
        var buffer = new MemoryStream();
        new PdfFile.ValueWriter(buffer,whole:true).Write(operand);
        return Encoding.Latin1.GetString(buffer.ToArray());
    }

    /// <summary>A program in which some parts are replaced, everything else stays byte by byte. The parts are given in their order.</summary>
    internal static byte[] Spliced(byte[] program,IReadOnlyList<(int From,int To,string Text)> parts)
    {
        if (parts.Count == 0) return program;
        var result = new MemoryStream(program.Length);
        int at = 0;
        foreach (var (from,to,text) in parts)
        {
            result.Write(program.AsSpan(at..from));
            result.Write(Encoding.Latin1.GetBytes(text));
            at = to;
        }
        result.Write(program.AsSpan(at));
        return result.ToArray();
    }

    // What a program can set for the operators that follow: colors with their spaces, text and lines.
    static readonly string[][] Settings = [["cs"],["sc","scn"],["CS"],["SC","SCN"],["Tf"],["Tc"],["Tw"],["Tz"],["TL"],["Ts"],["Tr"],["w"],["J"],["j"],["M"],["d"],["ri"],["i"]];

    static readonly Dictionary<string,int> SettingOf = Settings.SelectMany((names,i) => names.Select(n => (n,i))).ToDictionary(p => p.n,p => p.i);

    static bool White(byte value) => value is 0 or 9 or 10 or 12 or 13 or 32;

    /// <summary>8.4. A program without what nothing depends on any more: settings, spaces and clip paths for things that are not drawn
    /// any more, and parts that have nothing in them. So it does not tell what nobody sees.</summary>
    /// <param name="named">The property lists that marked content names.</param>
    internal static byte[] Settled(byte[] program,List<ContentOperation> operations,Func<string,Dict?> named)
    {
        int count = operations.Count, painted = 0, kept = 0;
        bool[] setting = new bool[count], needed = new bool[count], gone = new bool[count];
        var spaces = new int[count];
        Array.Fill(spaces,-1);
        var now = new int[Settings.Length];
        Array.Fill(now,-1);
        // What concerns everything that is drawn later: other states, spaces and clip paths. A clip path has several operators.
        var states = ImmutableStack<int>.Empty;
        var clips = new Dictionary<int,int[]>();
        var path = new List<int>();
        bool clip = false;
        var open = new Stack<(int At,int[] Now,ImmutableStack<int> States,int Painted)>();
        var sections = new Stack<(int At,int Painted,int Kept)>();
        var empty = new Dictionary<int,int>();
        var text = new List<int>();
        int before = -1;
        for (int i = 0; i < count; i++)
        {
            string name = operations[i].Name;
            switch (name)
            {
                case "q": open.Push((i,(int[])now.Clone(),states,painted)); break;
                case "Q" when open.TryPop(out var begin):
                    (now,states) = (begin.Now,begin.States);
                    if (painted == begin.Painted) gone[i] = gone[begin.At] = true;
                    break;
                case "g" or "rg" or "k": Set(0,1); break;
                case "G" or "RG" or "K": Set(2,3); break;
                case "cs": Set(0,1); break;
                case "CS": Set(2,3); break;
                case "sc" or "scn":
                    spaces[i] = now[0];
                    Set(1);
                    break;
                case "SC" or "SCN":
                    spaces[i] = now[2];
                    Set(3);
                    break;
                case "gs" or "cm": State(); break;
                case "m" or "l" or "c" or "v" or "y" or "h" or "re": path.Add(i); break;
                case "W" or "W*":
                    path.Add(i);
                    clip = true;
                    break;
                case "n":
                    if (clip)
                    {
                        Need(17);
                        State();
                        clips[i] = [.. path];
                    }
                    else
                    {
                        gone[i] = true;
                        foreach (int part in path) gone[part] = true;
                    }
                    End();
                    break;
                case "f" or "F" or "f*": Paint(1,16,17); break;
                case "S" or "s": Paint(3,11,12,13,14,15,16,17); break;
                case "sh": Paint(16,17); break;
                case "B" or "B*" or "b" or "b*" or "Do" or "BI" or "Tj" or "TJ" or "'" or "\"":
                    for (int k = 0; k < now.Length; k++) Need(k);
                    Paint();
                    break;
                case "BT":
                    text = [i];
                    before = painted;
                    break;
                case "Td" or "Tm": text.Add(i); break;
                case "T*":
                    text.Add(i);
                    Need(8);
                    break;
                // 9.4.2. It is a setting as well.
                case "TD":
                    now[8] = -1;
                    before = -1;
                    break;
                case "ET":
                    text.Add(i);
                    if (painted == before) foreach (int part in text) gone[part] = true;
                    before = -1;
                    break;
                case "BMC" or "BDC": sections.Push((i,painted,kept)); break;
                case "EMC" when sections.TryPop(out var begin):
                    if (painted == begin.Painted && kept == begin.Kept)
                    {
                        if (!Says(operations[begin.At]))
                        {
                            gone[i] = gone[begin.At] = true;
                            break;
                        }
                        empty.Add(begin.At,i);
                    }
                    kept++;
                    break;
                default:
                    if (SettingOf.TryGetValue(name,out int one)) Set(one);
                    else painted++;
                    break;
            }

            void Set(params ReadOnlySpan<int> places)
            {
                foreach (int place in places) now[place] = i;
                setting[i] = true;
            }

            void State()
            {
                states = states.Push(i);
                setting[i] = true;
            }
        }
        foreach (var (end,parts) in clips)
            if (!needed[end]) foreach (int part in parts) gone[part] = true;
        for (int i = 0; i < count; i++) gone[i] |= setting[i] && !needed[i];
        var removed = new List<(int From,int To,string Text)>();
        for (int i = 0; i < count; i++)
        {
            // 14.6.3. Clip paths for what follows are no content of a part that has nothing else.
            if (empty.TryGetValue(i,out int last) && Array.FindIndex(gone,i+1,last-i-1,g => !g) >= 0)
            {
                removed.Add((operations[i].End,operations[i].End," EMC"));
                gone[last] = true;
            }
            if (!gone[i]) continue;
            int from = operations[i].Start, to = operations[i].End;
            // The space behind it goes too if there is some before it.
            if (from == 0 || White(program[from-1])) while (to < program.Length && White(program[to])) to++;
            removed.Add((from,to,""));
        }
        return Spliced(program,removed);

        void Need(params ReadOnlySpan<int> settings)
        {
            foreach (int setting in settings)
            {
                int by = now[setting];
                if (by < 0) continue;
                needed[by] = true;
                if (spaces[by] >= 0) needed[spaces[by]] = true;
            }
        }

        void Paint(params ReadOnlySpan<int> settings)
        {
            Need(settings);
            // What has been needed before has made everything needed that was set earlier.
            for (var at = states; !at.IsEmpty && !needed[at.Peek()]; at = at.Pop()) needed[at.Peek()] = true;
            painted++;
            End();
        }

        void End()
        {
            path.Clear();
            clip = false;
        }

        // 14.6.2. Content that belongs to a structure element or has a text of its own.
        bool Says(ContentOperation section) => section.Name == "BDC" &&
            ((section.Operands.Length == 2 ? section.Operands[1] is string name ? named(name) : section.Operands[1] as Dict : null) is not { } list || list.ContainsKey("MCID") || ContentEditor.Said.Any(list.ContainsKey));
    }

    /// <summary>7.8.3. Whether a program draws something that has no resources of its own and uses the ones of the program instead.</summary>
    internal static bool Shares(PdfFile file,Dict resources,IEnumerable<(string Category,string Name)> used)
    {
        foreach (var (category,name) in used)
        {
            if (category is not ("XObject" or "Font") || file.Dictionary(file.Dictionary(resources.Get(category))?.Get(name)) is not { } item) continue;
            if (file.Name(item.Get("Subtype")) is "Form" or "Type3" && file.Dictionary(item.Get("Resources")) == null) return true;
        }
        return false;
    }

    /// <summary>The resources that operators name.</summary>
    internal static void Used(IEnumerable<ContentOperation> operations,HashSet<(string Category,string Name)> used)
    {
        foreach (var op in operations)
        {
            var last = op.Operands.Length == 0 ? null : op.Operands[^1] as string;
            var (category,name) = op.Name switch
            {
                "Do" => ("XObject",last), "gs" => ("ExtGState",last), "sh" => ("Shading",last), "cs" or "CS" => ("ColorSpace",last),
                "scn" or "SCN" => ("Pattern",last), "Tf" => ("Font",op.Operands.FirstOrDefault() as string),
                "BDC" or "DP" => ("Properties",op.Operands.Length == 2 ? last : null),
                // 8.9.7. A palette can stand on a color space that has a name.
                "BI" => ("ColorSpace",(op.Image?.Get("ColorSpace") is object?[] { Length:>1 } palette ? palette[1] : op.Image?.Get("ColorSpace")) as string),
                _ => ("",null)
            };
            if (name != null) used.Add((category,name));
        }
    }
}

/// <summary>7.8. Changes in the programs of a page. A form, a picture or a pattern that is drawn elsewhere too gets a copy for
/// this page, so that everything else keeps its look.</summary>
sealed class ContentEditor
{
    readonly PdfFile.PlannedObjects objects;
    readonly Reference page;
    readonly PdfPage view;
    readonly Interpreter reader;
    readonly DrawnObjects drawn;
    readonly int number;
    readonly CancellationToken token;
    readonly Dictionary<ContentTrace.Run,ProgramEdit> edits = [];
    readonly Dictionary<Dict,ResourceNames> names = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<Dict,int> uses = new(ReferenceEqualityComparer.Instance);

    /// <param name="number">The number of the page, one-based.</param>
    internal ContentEditor(PdfFile.PlannedObjects objects,Reference page,PdfPage view,int number,Interpreter reader,DrawnObjects drawn,CancellationToken token)
    {
        (this.objects,this.page,this.view,this.reader,this.drawn,this.number,this.token) = (objects,page,view,reader,drawn,number,token);
        Trace = reader.Trace!;
        reader.TracePage();
        foreach (var run in Trace.Runs)
        {
            if (run.Owner != null) uses[run.Owner] = uses.GetValueOrDefault(run.Owner)+1;
            foreach (var mark in run.Marks)
                if (mark is ContentTrace.ImageMark { Image: { Number:not null } image }) uses[image] = uses.GetValueOrDefault(image)+1;
        }
    }

    internal ContentTrace Trace { get; }
    internal PdfFile.PlannedObjects Objects => objects;
    internal Interpreter Reader => reader;
    internal PdfPage View => view;

    /// <summary>The program of a run, to be changed.</summary>
    internal ProgramEdit Of(ContentTrace.Run run)
    {
        if (edits.TryGetValue(run,out var known)) return known;
        if (!names.TryGetValue(run.Resources,out var resources)) names[run.Resources] = resources = new(objects,run.Resources);
        return edits[run] = new(run,reader.Operations(run.Data,run.Resources,out _,token),resources);
    }

    /// <summary>Whether nothing but one operator of this page draws an object, so that it can be changed itself.</summary>
    internal bool Alone(Dict item) => item is { Number:not null,ExplicitCryptFilter:null } && uses.GetValueOrDefault(item) == 1 &&
        !Trace.Repeated.Contains(item) && !drawn.Elsewhere(item,number);

    readonly Dictionary<ContentTrace.Run,SortedSet<int>> touched = [];

    /// <summary>The content that structure elements are made of and that is not any more what it was: the number of its parent tree
    /// entry and the one of the marked content, which is missing for a whole object.</summary>
    internal List<(int Key,int? Content)> Elements { get; } = [];

    /// <summary>Take note of an operator that does not show any more what it did.</summary>
    internal void Touch(ContentTrace.Run run,int index)
    {
        if (!touched.TryGetValue(run,out var places)) touched[run] = places = [];
        places.Add(index);
    }

    /// <summary>Whether everything is still there and only comes at another time, so that whatever is said about it stays true.</summary>
    internal bool Rearranged { get; set; }

    internal bool Touched(ContentTrace.Run run,int index) => touched.TryGetValue(run,out var places) && places.Contains(index);

    /// <summary>14.6. What programs say in place of the content around these operators goes.</summary>
    internal void Forget()
    {
        if (Rearranged) return;
        for (int i = Trace.Runs.Count-1; i >= 0; i--)
            if (!Trace.IsLeft(Trace.Runs[i]) && touched.TryGetValue(Trace.Runs[i],out var places)) Forget(Trace.Runs[i],places);
    }

    void Forget(ContentTrace.Run run,SortedSet<int> places)
    {
        var edit = Of(run);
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
        var owner = run.Caller == null ? view.Page : run.Owner!;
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
        Touch(run.Caller,Of(run.Caller).IndexOf(run.At));
    }

    /// <summary>What a property list or a structure element says in place of its content.</summary>
    internal static readonly string[] Said = ["ActualText","Alt","E"];

    // 14.6.2. References have to stand in the resources.
    internal static bool Direct(object? value) => value switch
    {
        Reference => false, Dict d => d.Stream == null && d.Values.All(Direct), object?[] items => items.All(Direct), _ => true
    };

    /// <summary>What holds the programs that have been changed: the page, a form, or the copy of a form that is drawn elsewhere as well.</summary>
    internal IReadOnlyDictionary<ContentTrace.Run,Reference> Written { get; private set; } = new Dictionary<ContentTrace.Run,Reference>();

    internal void Write()
    {
        var changed = new Dictionary<ContentTrace.Run,Reference>();
        Written = changed;
        var written = new Dictionary<ContentTrace.Run,List<ContentOperation>>();
        // From the inside to the outside: a program that calls a copy is changed by that itself.
        for (int i = Trace.Runs.Count-1; i >= 0; i--)
        {
            token.ThrowIfCancellationRequested();
            var run = Trace.Runs[i];
            if (!edits.TryGetValue(run,out var edit) || !edit.Changed || Trace.IsLeft(run)) continue;
            var program = edit.Build();
            written[run] = reader.Operations(program,run.Resources,out bool whole,token);
            if (whole && edit.Shorter && ProgramEdit.Settled(program,written[run],name => objects.Dictionary(edit.Names.Get("Properties",name))) is var settled && settled != program)
            {
                program = settled;
                written[run] = reader.Operations(program,run.Resources,out _,token);
            }
            if (run.Caller == null) objects.Set(changed[run] = page,"Contents",objects.Add(PageOverlay.Stream(program)));
            else if (Alone(run.Owner!)) objects.Rewrite(changed[run] = objects.File.ReferenceTo(run.Owner!),program);
            else
            {
                // The tags of the document mean the form that stays.
                var copy = ObjectPlan.Copy(run.Owner,"Length","Filter","DecodeParms","F","FFilter","FDecodeParms","DL","StructParents","StructParent","Metadata","PieceInfo","LastModified");
                Call(run,changed[run] = objects.Add(PageOverlay.Stream(program,copy)));
            }
        }
        var named = new HashSet<Dict>(ReferenceEqualityComparer.Instance);
        foreach (var (shared,own) in names)
        {
            var sharing = Trace.Runs.Where(r => r.Resources == shared && !Trace.IsLeft(r)).ToArray();
            if (!sharing.Any(changed.ContainsKey) && !own.Changed) continue;
            // What was named before and is not any more is not kept for the page either.
            HashSet<(string Category,string Name)> before = [], after = [];
            foreach (var run in sharing)
            {
                var operations = edits.TryGetValue(run,out var edit) ? edit.Operations : reader.Operations(run.Data,run.Resources,out _,token);
                ProgramEdit.Used(operations,before);
                ProgramEdit.Used(written.GetValueOrDefault(run) ?? operations,after);
            }
            // A pattern that is chosen and not used has to lead to something as well.
            foreach (var (category,name) in after)
                if (category == "Pattern" && objects.File.Dictionary(own.Get(category,name)) is { } pattern)
                {
                    named.Add(pattern);
                    if (objects.File.Dictionary(pattern.Get("Shading")) is { } shading) named.Add(shading);
                }
            foreach (var (category,name) in before.Except(after)) own.Drop(category,name);
            if (!own.Changed) continue;
            var entries = objects.Add(own.Entries);
            if (shared == view.Resources) objects.Set(page,"Resources",entries);
            foreach (var run in sharing)
                if (run.Caller != null && changed.TryGetValue(run,out var owner) && objects.File.Dictionary(run.Owner!.Get("Resources")) == shared) objects.Set(owner,"Resources",entries);
        }
        drawn.Update(number,Trace,changed,named);
    }

    // The operator that draws a form, sets a mask or chooses a pattern names the copy.
    void Call(ContentTrace.Run run,Reference copy)
    {
        var caller = Of(run.Caller!);
        int index = caller.IndexOf(run.At);
        var operation = caller.Operations[index];
        string name = operation.Operands[^1] as string ?? throw new InvalidDataException("Expected a PDF resource name.");
        switch (run.Kind)
        {
            case "SoftMask":
                var state = ObjectPlan.Copy(objects.Dictionary(caller.Names.Get("ExtGState",name)));
                var mask = ObjectPlan.Copy(objects.Dictionary(state.Get("SMask")));
                mask["G"] = copy;
                state["SMask"] = mask;
                caller.Replace(index,caller.Names.Use("ExtGState",objects.Add(state),"GS")+" gs");
                break;
            case "Pattern":
                var values = string.Concat(operation.Operands[..^1].Select(v => PageOverlay.Number(v as double? ?? 0)+" "));
                caller.Replace(index,values+caller.Names.Use("Pattern",copy,"P")+" "+operation.Name);
                break;
            default:
                caller.Replace(index,caller.Names.Use("XObject",copy,"Fm")+" Do");
                break;
        }
    }
}

/// <summary>Which forms, pictures and patterns are drawn on the pages of a document and by the looks of its annotations. A
/// dictionary of resources can name many more, for example when a single one serves all pages.</summary>
sealed class DrawnObjects(PdfFile file,IReadOnlyList<PdfPage> pages,Func<PdfPage,Interpreter> reader,CancellationToken token)
{
    // Behind the pages one place for everything else that draws.
    readonly HashSet<Dict>?[] named = new HashSet<Dict>?[pages.Count+1], drawn = new HashSet<Dict>?[pages.Count+1];
    readonly HashSet<Dict> left = new(ReferenceEqualityComparer.Instance);
    int remaining = 20_000_000;

    void Charge()
    {
        if (--remaining < 0) throw new InvalidDataException("PDF resource limit.");
        if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
    }

    /// <summary>Whether something is drawn elsewhere than on a page, or anywhere at all if the number is none of a page.</summary>
    internal bool Elsewhere(Dict item,int number)
    {
        for (int i = 0; i <= pages.Count; i++)
            if (i != number-1 && Named(i).Contains(item) && Drawn(i).Contains(item)) return true;
        return false;
    }

    // The programs that are carried out by themselves. Some of them are objects that a program can draw too.
    IEnumerable<(Dict? Own,Func<byte[]?> Program,Dict Resources)> Programs(int i)
    {
        if (i < pages.Count)
        {
            yield return (null,() => reader(pages[i]).PageProgram().Program,pages[i].Resources);
            yield break;
        }
        foreach (var page in pages)
            foreach (var raw in file.Array(page.Page.Get("Annots")))
            {
                Charge();
                if (file.Dictionary(raw) is not { } note) continue;
                foreach (var state in file.Dictionary(note.Get("AP"))?.Values ?? Enumerable.Empty<object?>())
                {
                    if (file.Dictionary(state) is not { } look) continue;
                    foreach (var form in look.Stream != null ? [look] : look.Values.Select(file.Dictionary))
                        if (form?.Stream != null) yield return Form(form,page.Resources);
                }
                var faces = file.Dictionary(note.Get("MK"));
                foreach (var form in new[] { faces?.Get("I"),faces?.Get("RI"),faces?.Get("IX"),note.Get("RO") }.Select(file.Dictionary))
                    if (form?.Stream != null) yield return Form(form,page.Resources);
            }
        // 12.7.7. Pages that are not in the document yet.
        foreach (string tree in new[] { "Pages","Templates" })
            foreach (var (_,raw) in file.NamedEntries(tree))
            {
                Charge();
                if (file.Dictionary(raw) is not { Stream:null } hidden) continue;
                yield return (null,() => Joined(hidden.Get("Contents")),file.Dictionary(hidden.Get("Resources")) ?? new());
            }

        (Dict?,Func<byte[]?>,Dict) Form(Dict form,Dict around) => (form,() => file.Decode(form),file.ProgramResources(form,around));

        byte[] Joined(object? contents)
        {
            var program = new MemoryStream();
            foreach (var part in file.Resolve(contents) is object?[] several ? several : [contents])
                if (file.Dictionary(part) is { Stream:not null } stream)
                {
                    program.Write(file.Decode(stream));
                    program.WriteByte(10);
                }
            return program.ToArray();
        }
    }

    /// <summary>What the programs of annotations and of pages that are not in the document yet draw with.</summary>
    internal IEnumerable<Dict> Others => Programs(pages.Count).Select(p => p.Resources);

    static readonly string[] Categories = ["XObject","Pattern","Shading","ExtGState","Font"];

    // What an entry of a resource dictionary makes a program draw.
    Dict? Target(string category,object? raw)
    {
        var item = file.Dictionary(raw);
        return category switch
        {
            "ExtGState" => file.Dictionary(file.Dictionary(item?.Get("SMask"))?.Get("G")),
            "Pattern" when item is { Stream:null } => file.Dictionary(item.Get("Shading")),
            _ => item
        };
    }

    // 8.7.4.2. A pattern that only leads to a shading.
    Dict? Painted(string category,object? raw) => category == "Pattern" && file.Dictionary(raw) is { Stream:null } pattern ? pattern : null;

    // Pages that share a dictionary also share what it leads to.
    readonly Dictionary<Dict,HashSet<Dict>> shared = new(ReferenceEqualityComparer.Instance);

    // Everything the dictionaries lead to.
    HashSet<Dict> Named(int i)
    {
        if (named[i] is { } known) return known;
        if (i < pages.Count && shared.TryGetValue(pages[i].Resources,out var same)) return named[i] = same;
        var found = new HashSet<Dict>(ReferenceEqualityComparer.Instance);
        if (i < pages.Count) shared[pages[i].Resources] = found;
        var open = new Stack<Dict>();
        foreach (var (own,_,resources) in Programs(i))
        {
            if (own != null) found.Add(own);
            open.Push(resources);
        }
        var seen = new HashSet<Dict>(ReferenceEqualityComparer.Instance);
        while (open.TryPop(out var resources))
        {
            if (!seen.Add(resources)) continue;
            foreach (var category in Categories)
                foreach (var raw in file.Dictionary(resources.Get(category))?.Values ?? Enumerable.Empty<object?>())
                {
                    Charge();
                    if (Painted(category,raw) is { } pattern) found.Add(pattern);
                    if (Target(category,raw) is not { } item) continue;
                    if (item.Stream != null) found.Add(item);
                    if (file.Dictionary(item.Get("Resources")) is { } inner) open.Push(inner);
                }
        }
        return named[i] = found;
    }

    HashSet<Dict> Drawn(int i)
    {
        if (drawn[i] is { } known) return known;
        return drawn[i] = Reach(Programs(i),reader(pages[Math.Min(i,pages.Count-1)]));
    }

    /// <summary>What is drawn by something else than the pages themselves: by annotations and by pages that are not in the document yet.</summary>
    internal HashSet<Dict> Aside() => Drawn(pages.Count);

    /// <summary>Everything that some programs draw, with what those draw in turn.</summary>
    internal HashSet<Dict> Reach(IEnumerable<(Dict? Own,Func<byte[]?> Program,Dict Resources)> several,Interpreter programs)
    {
        var found = new HashSet<Dict>(ReferenceEqualityComparer.Instance);
        var open = new Stack<(byte[] Program,Dict Resources)>();
        foreach (var (own,program,resources) in several)
            if ((own == null || found.Add(own)) && program() is { } first) open.Push((first,resources));
        while (open.TryPop(out var next))
        {
            var used = new HashSet<(string Category,string Name)>();
            ProgramEdit.Used(programs.Operations(next.Program,next.Resources,out _,token),used);
            foreach (var (category,name) in used)
            {
                Charge();
                if (!Categories.Contains(category)) continue;
                var raw = file.Dictionary(next.Resources.Get(category))?.Get(name);
                if (Painted(category,raw) is { } pattern) found.Add(pattern);
                if (Target(category,raw) is not { } item) continue;
                if (category == "Font")
                {
                    // 9.6.5. Every letter of such a font is a program.
                    if (file.Dictionary(item.Get("CharProcs")) is not { } letters || !found.Add(item)) continue;
                    foreach (var letter in letters.Values)
                        if (file.Dictionary(letter) is { Stream:not null } program) open.Push((file.Decode(program),file.ProgramResources(program,next.Resources,true,file.Dictionary(item.Get("Resources")))));
                }
                else if (item.Stream != null && found.Add(item) && (category != "XObject" || file.Name(item.Get("Subtype")) == "Form") && !item.ContainsKey("ShadingType"))
                    open.Push((file.Decode(item),file.ProgramResources(item,next.Resources)));
            }
        }
        return found;
    }

    /// <summary>What a page draws once it has been changed. Copies for it are not among them.</summary>
    /// <param name="named">What its programs still lead to without drawing anything with it.</param>
    internal void Update(int number,ContentTrace trace,IReadOnlyDictionary<ContentTrace.Run,Reference> changed,IEnumerable<Dict> named)
    {
        var now = new HashSet<Dict>(named,ReferenceEqualityComparer.Instance);
        var before = new HashSet<Dict>(ReferenceEqualityComparer.Instance);
        foreach (var run in trace.Runs)
        {
            bool gone = trace.IsLeft(run);
            if (run.Owner is { } owner) (gone || changed.TryGetValue(run,out var other) && other.Id != owner.Number ? before : now).Add(owner);
            foreach (var mark in run.Marks)
            {
                var place = gone || trace.Gone.Contains(mark) ? before : now;
                Put(place,(mark as ContentTrace.ImageMark)?.Image);
                Put(place,(mark as ContentTrace.ShadingMark)?.Shading);
                Put(place,(mark as ContentTrace.ShadingMark)?.Pattern);
                foreach (var pattern in new[] { mark.Fills?.Pattern,mark.Strokes?.Pattern })
                {
                    Put(place,pattern);
                    Put(place,file.Dictionary(pattern?.Get("Shading")));
                }
            }
        }
        left.UnionWith(before.Except(now));
        // The cell of a pattern, or the letter of a font, that is drawn many times is not looked into.
        if (trace.Repeated.Count != 0 || trace.Procedures.Count != 0) now.UnionWith(Drawn(number-1).Except(before));
        drawn[number-1] = now;

        static void Put(HashSet<Dict> place,Dict? item)
        {
            if (item?.Number != null) place.Add(item);
        }
    }

    /// <summary>Take everything out of the document that nothing draws any more.</summary>
    internal void Clear(PdfFile.PlannedObjects objects)
    {
        foreach (var item in left)
            if (item.Number != null && !Elsewhere(item,0)) objects.Erase(file.ReferenceTo(item));
    }
}
