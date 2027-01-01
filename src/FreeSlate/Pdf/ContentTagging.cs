using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

/// <summary>14.6. Says in the programs of a page which element everything belongs to that they draw. What they draw stays the same: marks
/// come between their operators, and strings that belong to several elements are shown one after the other.</summary>
/// <param name="read">The trace of the page that the elements have been made from.</param>
sealed class ContentTagging(ContentEditor editor,int page,ContentTrace read,FlowTags tags,CancellationToken token)
{
    // What some operators draw: nothing that matters, only spaces, something that belongs to one element, or to several.
    readonly record struct Content(DrawnPart? Part,bool Spaces = false,bool Several = false)
    {
        internal bool Nothing => Part == null && !Spaces && !Several;

        public static Content operator +(Content a,Content b) =>
            a.Nothing ? b : b.Nothing ? a : a.Several || b.Several ? new(null,Several:true) : a.Spaces ? b : b.Spaces || a.Part == b.Part ? a : new(null,Several:true);
    }

    // What the programs draw, and when they begin to do so.
    readonly Dictionary<ContentTrace.Run,(Content Sum,int Order)> contents = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<ContentTrace.Run,List<ContentTrace.Run>> called = new(ReferenceEqualityComparer.Instance);

    /// <summary>The programs that have marked content now.</summary>
    internal Dictionary<ContentTrace.Run,TaggedProgram> Programs { get; } = new(ReferenceEqualityComparer.Instance);

    internal void Run()
    {
        var runs = editor.Trace.Runs;
        if (read.Runs.Count < runs.Count) throw new InvalidDataException("PDF content has changed.");
        foreach (var run in runs)
            if (run is { Caller: { } caller, Kind: "Form" })
                if (called.TryGetValue(caller,out var list)) list.Add(run);
                else called[caller] = [run];
        // From the inside to the outside: how a form is marked depends on what it draws.
        for (int i = runs.Count-1; i >= 0; i--)
        {
            token.ThrowIfCancellationRequested();
            if (runs[i].Marks.Count != read.Runs[i].Marks.Count) throw new InvalidDataException("PDF content has changed.");
            if (!PageSight.Apart(runs[i])) Mark(runs[i],read.Runs[i]);
        }
    }

    void Mark(ContentTrace.Run run,ContentTrace.Run known)
    {
        var edit = editor.Of(run);
        var operations = edit.Operations;
        int count = operations.Count;
        // What each operator draws. That of a path is known at its last operator, where the first one is noted.
        var drawn = new Content[count];
        var (first,order) = (new int[count],new int[count]);
        Array.Fill(order,-1);
        var strings = new Dictionary<int,List<ContentTrace.TextMark>>();
        var forms = new Dictionary<int,ContentTrace.Run>();
        var marks = new Dictionary<int,ContentTrace.Mark>();
        foreach (var mark in known.Marks)
        {
            int at = edit.IndexOf(mark.At);
            if (order[at] < 0 && mark.Look is { } look) order[at] = look.Order;
            if (mark is ContentTrace.TextMark text)
            {
                if (!strings.TryGetValue(at,out var list)) strings[at] = list = [];
                list.Add(text);
            }
            else if (mark is not ContentTrace.ShadingMark { Pattern:not null }) marks[at] = mark;
        }
        foreach (var inner in called.GetValueOrDefault(run) ?? [])
        {
            int at = edit.IndexOf(inner.At);
            forms[at] = inner;
            order[at] = contents.TryGetValue(inner,out var known1) ? known1.Order : -1;
        }
        int path = -1;
        for (int i = 0; i < count; i++)
        {
            first[i] = i;
            switch (operations[i].Name)
            {
                case "m" or "l" or "c" or "v" or "y" or "h" or "re" or "W" or "W*":
                    if (path < 0) path = i;
                    break;
                case "n": path = -1; break;
                case "f" or "F" or "f*" or "S" or "s" or "B" or "B*" or "b" or "b*":
                    if (path >= 0) first[i] = path;
                    path = -1;
                    drawn[i] = Of(i);
                    break;
                case "sh" or "BI": drawn[i] = Of(i); break;
                case "Do": drawn[i] = !forms.TryGetValue(i,out var form) ? Of(i) : contents.GetValueOrDefault(form).Sum is { Nothing:false } inner ? inner : new(null,Spaces:true); break;
                case "Tj" or "TJ" or "'" or "\"":
                    drawn[i] = new(null,Spaces:true);
                    foreach (var text in strings.GetValueOrDefault(i) ?? [])
                        for (int k = 0; k < text.Letters.Count; k++) drawn[i] += tags.Of(text,k) is { } part ? new(part) : text.Letters[k].Ink == null ? new(null,Spaces:true) : new(DrawnPart.Ornament);
                    break;
            }
        }
        var until = Marks(operations);
        var (own,gone) = (new bool[count],new bool[count]);
        var numbers = new List<(int At,string Text)>();
        for (int i = 0; i < count; i++)
        {
            if (operations[i].Name is not ("BDC" or "BMC") || operations[i].Operands is not [string tag,..]) continue;
            var list = operations[i].Operands.Length < 2 ? null : operations[i].Operands[1] is string name ? editor.Objects.Dictionary(edit.Names.Get("Properties",name)) : operations[i].Operands[1] as Dict;
            // 14.8.2.2. What the program calls an ornament is none of the content. Everything else that such a mark says stays.
            own[i] = tag == "Artifact" && !tags.Doubted && until[i] != 0;
            if (own[i])
            {
                for (int k = i; k < until[i]; k++) if (!drawn[k].Nothing) drawn[k] = new(DrawnPart.Ornament);
            }
            // 14.9.4. A text that stands for all of its letters cannot be parted.
            else if (list != null && ContentEditor.Said.Any(list.ContainsKey) && until[i] != 0 && !Enumerable.Range(i,until[i]-i).Any(k => forms.ContainsKey(k) && drawn[k].Several) && Whole(i,until[i]) is { } part)
                for (int k = i; k < until[i]; k++) if (!drawn[k].Nothing) drawn[k] = new(part);
            // The numbers of a structure that is not there any more lead to nothing, and here they would lead to something else.
            bool doubted = tag == "Artifact" && tags.Doubted;
            if (!doubted && list?.ContainsKey("MCID") != true) continue;
            var rest = doubted ? [] : ObjectPlan.Copy(list,"MCID");
            // 14.9. What replaces letters, and their language, stands at a span.
            if (ContentEditor.Said.Any(rest.ContainsKey) || rest.ContainsKey("Lang")) tag = "Span";
            if (rest.Count != 0) numbers.Add((i,PdfFile.PdfName(tag)+" "+(rest.Count <= 8 && ContentEditor.Direct(rest) ? ProgramEdit.Written(rest) : edit.Names.Use("Properties",editor.Objects.Add(rest),"MC"))+" BDC"));
            else
            {
                // A mark that says nothing else goes.
                foreach (int at in until[i] == 0 ? [i] : new[] { i,until[i] })
                {
                    numbers.Add((at," "));
                    gone[at] = true;
                }
            }
        }
        var ends = Pairs(operations,gone,out var crossed);

        // What stands between two operators that belong together, from the inside to the outside.
        var within = new Content[count];
        var open = new Stack<(int At,Content Sum)>();
        Content sum = default;
        for (int i = 0; i < count; i++)
        {
            if (ends[i] != 0)
            {
                open.Push((i,sum));
                sum = default;
            }
            else if (open.Count != 0 && ends[open.Peek().At] == i)
            {
                var (at,before) = open.Pop();
                within[at] = sum;
                sum = before+(own[at] ? new Content(null,Several:true) : sum);
            }
            else sum += crossed[i] ? new(null,Several:true) : drawn[i];
            if (own[i] && crossed[i]) i = until[i];
        }
        contents[run] = (sum,Order(0,count-1));
        // 14.7.4.3. Its caller marks a form that belongs to one element as a whole. If it is drawn elsewhere as well it can stay as it is.
        bool parted = run.Caller == null || sum.Several;
        if (parted || editor.Alone(run.Owner!)) foreach (var (at,text) in numbers) edit.Replace(at,text);
        if (!parted) return;
        var program = new TaggedProgram(page) { Form = run.Caller != null };

        // The operators that belong to the same element one after the other are one piece. Those that only show spaces go with the ones before them.
        DrawnPart? now = null;
        int from = -1, to = -1, spaces = -1, last = -1;
        string opening = "";
        for (int i = 0; i < count; i++)
        {
            if (crossed[i])
            {
                Close();
                if (own[i]) i = until[i];
            }
            else if (ends[i] != 0)
            {
                if (own[i])
                {
                    Close();
                    i = ends[i];
                }
                else if (within[i].Several) Close();
                else
                {
                    if (!within[i].Nothing) Take(i,ends[i],within[i].Part);
                    i = ends[i];
                }
            }
            // The end of something that is not marked as a whole.
            else if (operations[i].Name is "Q" or "ET" or "EMC" && !gone[i]) Close();
            else if (drawn[i].Several && strings.ContainsKey(i)) Part(i);
            else if (drawn[i].Several) Close();
            else if (!drawn[i].Nothing) Take(first[i],i,drawn[i].Part);
        }
        Close();
        if (program.Parts.Count != 0) Programs[run] = program;

        void Close()
        {
            if (now != null) edit.Wrap(from,to,opening,"EMC");
            else if (spaces >= 0) edit.Wrap(spaces,last,Opening(DrawnPart.Ornament,spaces,last),"EMC");
            (now,spaces) = (null,-1);
        }

        void Take(int begin,int end,DrawnPart? part)
        {
            if (part == null)
            {
                if (now != null) to = end;
                else
                {
                    if (spaces < 0) spaces = begin;
                    last = end;
                }
                return;
            }
            if (now == part)
            {
                to = end;
                return;
            }
            if (now == null && spaces >= 0) begin = spaces;
            else if (now != null) Close();
            (now,from,to,opening,spaces) = (part,begin,end,Opening(part,begin,end),-1);
        }

        int Order(int begin,int end)
        {
            for (int k = begin; k <= end; k++)
                if (order[k] >= 0) return order[k];
            return 0;
        }

        string Opening(DrawnPart part,int begin,int end)
        {
            if (part.Decorates) return part == DrawnPart.Pagination ? "/Artifact <</Type /Pagination>> BDC" : "/Artifact BMC";
            part.Contents.Add((program,program.Parts.Count,Order(begin,end)));
            part.Within |= Lines(begin);
            program.Parts.Add(part);
            return "/"+PdfFile.MarkedRole(part.Node!.Role)+" <</MCID "+(program.Parts.Count-1).ToString(CultureInfo.InvariantCulture)+">> BDC";
        }

        // Whether text has begun there and goes on.
        bool Lines(int at)
        {
            for (int k = at-1; k >= 0; k--)
                if (operations[k].Name is "BT" or "ET") return operations[k].Name == "BT";
            return false;
        }

        // Strings of several elements in one operator.
        void Part(int i)
        {
            var parts = Strings(operations[i],strings[i]);
            Take(i,i,parts[0].Part);
            var text = new StringBuilder(parts[0].Text);
            for (int k = 1; k < parts.Count; k++) text.Append("\nEMC\n").Append(Opening(now = parts[k].Part,i,i)).Append('\n').Append(parts[k].Text);
            edit.Replace(i,text.ToString());
        }

        Content Of(int i) => new(marks.TryGetValue(i,out var mark) && tags.Of(mark) is { } part ? part : DrawnPart.Ornament);

        DrawnPart? Whole(int begin,int end)
        {
            DrawnPart? found = null;
            for (int k = begin; k < end; k++)
            {
                IEnumerable<DrawnPart?> parts = strings.TryGetValue(k,out var texts) ? texts.SelectMany(t => Enumerable.Range(0,t.Letters.Count).Select(l => tags.Of(t,l))) : [drawn[k].Part];
                foreach (var part in parts)
                    if (part is { Decorates:false }) return part;
                    else found ??= part;
            }
            return found;
        }
    }

    // The operators of an array of strings, or of a single one, as several of the same kind that show one element after the other.
    List<(DrawnPart Part,string Text)> Strings(ContentOperation operation,List<ContentTrace.TextMark> marks)
    {
        var known = marks.ToDictionary(m => m.Part);
        var items = operation.Name == "TJ" && operation.Operands is [object?[] several] ? several : [operation.Operands.Length == 0 ? null : operation.Operands[^1]];
        var result = new List<(DrawnPart? Part,List<object?> Items)>();
        for (int k = 0; k < items.Length; k++)
        {
            if (items[k] is not byte[] bytes)
            {
                // A number moves the pen behind what has been shown.
                if (result.Count == 0) result.Add((null,[]));
                result[^1].Items.Add(items[k]);
                continue;
            }
            int from = 0;
            DrawnPart? now = null;
            if (known.TryGetValue(operation.Name == "TJ" ? k : marks[0].Part,out var mark))
                for (int l = 0; l < mark.Letters.Count; l++)
                {
                    var letter = mark.Letters[l];
                    var part = tags.Of(mark,l) ?? (letter.Ink == null ? null : DrawnPart.Ornament);
                    if (part == null || part == now) continue;
                    if (now != null)
                    {
                        Add(now,bytes[from..letter.At]);
                        from = letter.At;
                    }
                    now = part;
                }
            Add(now,bytes[from..]);
        }
        // What shows nothing at the beginning goes with what follows.
        if (result.Count > 1 && result[0].Part == null)
        {
            result[1].Items.InsertRange(0,result[0].Items);
            result.RemoveAt(0);
        }
        var said = result.ConvertAll(r => (r.Part ?? DrawnPart.Ornament,operation.Name == "TJ" ? ProgramEdit.Written(r.Items.ToArray())+" TJ" : ProgramEdit.Written(r.Items[0])+" Tj"));
        // 9.4.3. These begin a new line first, and one of them sets two distances.
        if (operation.Name is "'" or "\"")
            said[0] = (said[0].Item1,(operation.Name == "\"" && operation.Operands.Length == 3 ? ProgramEdit.Written(operation.Operands[0])+" Tw "+ProgramEdit.Written(operation.Operands[1])+" Tc " : "")+"T* "+said[0].Item2);
        return said;

        void Add(DrawnPart? part,byte[] bytes)
        {
            if (result.Count != 0 && (part == null || result[^1].Part == part)) result[^1].Items.Add(bytes);
            else if (result.Count != 0 && result[^1].Part == null)
            {
                result[^1].Items.Add(bytes);
                result[^1] = (part,result[^1].Items);
            }
            else result.Add((part,[bytes]));
        }
    }

    // Where the marks end, zero for all others. They can end within a graphics state that has begun after them.
    static int[] Marks(List<ContentOperation> operations)
    {
        var ends = new int[operations.Count];
        var open = new Stack<int>();
        for (int i = 0; i < operations.Count; i++)
            if (operations[i].Name is "BMC" or "BDC") open.Push(i);
            else if (operations[i].Name == "EMC" && open.TryPop(out int at)) ends[at] = i;
        return ends;
    }

    // Where what an operator begins has its end, zero for all others. Some programs end one thing within another one that they have begun later.
    static int[] Pairs(List<ContentOperation> operations,bool[] gone,out bool[] crossed)
    {
        var ends = new int[operations.Count];
        crossed = new bool[operations.Count];
        var open = new List<(int At,char Kind)>();
        for (int i = 0; i < operations.Count; i++)
        {
            if (gone[i]) continue;
            var (kind,begins) = operations[i].Name switch
            {
                "q" => ('q',true), "Q" => ('q',false), "BT" => ('T',true), "ET" => ('T',false), "BMC" or "BDC" => ('M',true), "EMC" => ('M',false), _ => (' ',false)
            };
            if (begins) open.Add((i,kind));
            else if (kind != ' ')
            {
                int at = open.FindLastIndex(o => o.Kind == kind);
                if (at >= 0 && at == open.Count-1) ends[open[at].At] = i;
                else
                {
                    crossed[i] = true;
                    if (at >= 0) crossed[open[at].At] = true;
                }
                if (at >= 0) open.RemoveAt(at);
            }
        }
        foreach (var (at,_) in open) crossed[at] = true;
        return ends;
    }
}
