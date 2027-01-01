using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Takes out of the programs of the pages what nobody sees on them. A form or a picture that is drawn in several places
    /// loses only what is hidden in all of them, so nothing is stored twice and every page looks as it did.</summary>
    sealed class HiddenContent
    {
        const PdfHiddenData Covering = PdfHiddenData.HiddenText|PdfHiddenData.RecognizedText|PdfHiddenData.CoveredContent|PdfHiddenData.CroppedContent;
        internal const PdfHiddenData Kinds = Covering|PdfHiddenData.HiddenLayers;

        /// <summary>Why nobody sees something: all of it, or some of its letters or figures.</summary>
        sealed class Verdict
        {
            internal PdfHiddenData Whole;
            internal PdfHiddenData[]? Parts;
            /// <summary>Where the hidden ones of the figures are.</summary>
            internal (double X,double Y,double R,double T)[]? Places;
            /// <summary>The name of the layer it is on.</summary>
            internal string Layer = "";
        }

        /// <summary>What one operator draws and nobody sees.</summary>
        sealed class Hidden
        {
            internal Verdict Why = new();
            /// <summary>None for a form.</summary>
            internal ContentTrace.Mark? Mark;
            /// <summary>What a form shows of which nobody sees anything.</summary>
            internal List<(ContentTrace.Mark Mark,Verdict Why)>? Inside;
            /// <summary>All strings of an operator that shows text, by their place in it.</summary>
            internal SortedDictionary<int,(ContentTrace.TextMark Text,PdfHiddenData[] Why)>? Strings;

            /// <summary>Whether nothing is left that anybody could read or see.</summary>
            internal bool Nothing => Strings == null ? Why.Whole != PdfHiddenData.None : Strings.Values.All(s => s.Text.Font != null &&
                Enumerable.Range(0,s.Why.Length).All(i => s.Why[i] != PdfHiddenData.None || Empty(s.Text.Letters[i])));
        }

        /// <summary>A program with what is hidden wherever it is drawn.</summary>
        sealed class Program(Dict? owner,Dict resources,int page)
        {
            internal readonly Dict? Owner = owner;
            internal readonly Dict Resources = resources;
            /// <summary>The page it was found on.</summary>
            internal readonly int Page = page;
            internal readonly SortedDictionary<int,Hidden> Operators = [];
            /// <summary>Where the operators stand that draw something.</summary>
            internal readonly HashSet<int> Draws = [];
            /// <summary>Those that show nothing but spaces.</summary>
            internal readonly Dictionary<int,ContentTrace.TextMark[]> Spaces = [];
            /// <summary>Where a form is drawn that has some hidden text in it.</summary>
            internal readonly Dictionary<int,Dict> Touched = [];
            /// <summary>Whether it has been looked at, has parts on layers, could have remarks, and has been finished.</summary>
            internal bool Begun, Layered, Remarks, Done;
        }

        /// <summary>The parts of a picture that are hidden wherever it is drawn.</summary>
        sealed class Shown(int page,Dict resources)
        {
            internal readonly Dict Resources = resources;
            internal readonly HashSet<int> Pages = [page];
            internal List<(ConvexArea Area,PdfHiddenData Why)>? Parts;
            internal Matrix Ctm;
        }

        readonly PdfDocument document;
        readonly PdfFile file;
        readonly PdfFile.PlannedObjects objects;
        readonly PdfHiddenData which;
        readonly HiddenFindings found;
        readonly CancellationToken token;
        readonly DrawnObjects drawn;
        readonly Interpreter reader;
        // What annotations, masks and patterns draw as well, which is not looked into.
        readonly HashSet<Dict> kept = new(ReferenceEqualityComparer.Instance), looked = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<Dict,Program> forms = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<Dict,Shown> pictures = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<Dict,bool> readable = new(ReferenceEqualityComparer.Instance);
        // The parts of pictures on the page that is looked at.
        readonly Dictionary<ContentTrace.Mark,List<(ConvexArea Area,PdfHiddenData Why)>> pieces = new(ReferenceEqualityComparer.Instance);
        readonly SortedSet<int> cropped = [], changed = [];
        // Pages that wait for the forms they draw, and the forms that have lost something.
        readonly List<(Program Page,byte[] Data)> waiting = [];
        readonly HashSet<Dict> shortened = new(ReferenceEqualityComparer.Instance);
        // The tags of what is gone, and of what has lost a part.
        readonly List<(Reference Owner,int Key,IReadOnlySet<int>? Contents)> emptied = [];
        readonly List<(int Key,int? Content)> partly = [];
        // What the operators that are gone have drawn.
        readonly HashSet<Dict> left = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<Dict,HashSet<string>> unnamed = new(ReferenceEqualityComparer.Instance);

        internal HiddenContent(PdfDocument document,PdfFile.PlannedObjects objects,PdfHiddenData which,HiddenLayers layers,HiddenFindings found,CancellationToken token)
        {
            (this.document,this.objects,this.which,this.layers,this.found,this.token) = (document,objects,which,layers,found,token);
            file = document.file;
            drawn = new(file,document.pages,p => document.Reader(p,token),token);
            reader = document.Reader(document.pages[0],token);
        }

        readonly HiddenLayers layers;

        /// <summary>The names that programs have given up, by the dictionary of their resources that has them.</summary>
        internal Dictionary<Dict,HashSet<string>> Unnamed => unnamed;

        /// <summary>Forms and pictures that some operator does not draw any more.</summary>
        internal IReadOnlySet<Dict> Left => left;

        bool Wants(PdfHiddenData kind) => (which & kind) != 0;

        internal void Run()
        {
            kept.UnionWith(drawn.Aside());
            for (int number = 1; number <= document.PageCount; number++)
            {
                token.ThrowIfCancellationRequested();
                using var part = file.Part();
                Page(number);
            }
            foreach (var form in forms.Values.ToArray()) Finish(form);
            foreach (var (program,data) in waiting)
            {
                using var part = file.Part();
                var strings = new List<(ContentTrace.TextMark,PdfHiddenData[])>();
                Finish(program,data,strings);
                if (strings.Count != 0) found.Letters(program.Page,strings);
            }
            foreach (var (image,shown) in pictures) Blank(image,shown);
            foreach (int number in cropped) Crop(number);
            foreach (int number in changed) Outdate(document.Page(number));
        }

        /// <summary>Tell the tags of the document what is gone.</summary>
        internal void Settle(PdfFile.StructureEditor tags)
        {
            if (partly.Count != 0) tags.Forget(partly,"ActualText","E");
            if (emptied.Count != 0) tags.RemoveContents(emptied);
        }

        void Page(int number)
        {
            var page = document.Page(number);
            var trace = new ContentTrace(token) { Looks = true };
            var own = document.Reader(page,token,trace);
            own.TracePage();
            if (trace.Runs.Count == 0) return;
            Keep(trace,page,own);
            var sight = new PageSight(trace,page.Width,page.Height,layers.Seen,image => Readable(image,page),token);
            pieces.Clear();
            var verdicts = Judge(trace,sight);
            var gone = Vanished(trace,verdicts);

            var strings = new List<(ContentTrace.TextMark,PdfHiddenData[])>();
            var inner = trace.Runs.Where(r => r.Caller != null && !PageSight.Apart(r)).ToLookup(r => r.Caller!);
            foreach (var run in trace.Runs)
            {
                if (PageSight.Apart(run)) continue;
                // Where it is drawn nobody sees anything of it, whatever it shows elsewhere.
                if (Above(run).Any(gone.Contains)) continue;
                if (run.Caller != null)
                {
                    if (!forms.TryGetValue(run.Owner!,out var form)) forms[run.Owner!] = form = new(run.Owner,run.Resources,number);
                    Merge(form,run,inner,verdicts,gone);
                }
                else
                {
                    var program = new Program(null,run.Resources,number);
                    Merge(program,run,inner,verdicts,gone);
                    if (program.Touched.Count == 0) Finish(program,run.Data,strings);
                    else waiting.Add((program,run.Data));
                }
                foreach (var mark in run.Marks)
                    if (mark is ContentTrace.ImageMark picture && !verdicts.ContainsKey(picture)) Picture(picture,run,number);
            }
            if (strings.Count != 0) found.Letters(number,strings);
            // A form that only this page draws is done, and what is known about it need not be kept.
            foreach (var owner in trace.Runs.Select(r => r.Owner).OfType<Dict>().Distinct().ToArray())
                if (forms.TryGetValue(owner,out var form) && !drawn.Elsewhere(owner,number)) Finish(form);
        }

        static IEnumerable<ContentTrace.Run> Above(ContentTrace.Run run)
        {
            for (var at = run; at != null; at = at.Caller) yield return at;
        }

        // What the cells of patterns, the letters of some fonts and masks draw.
        void Keep(ContentTrace trace,PdfPage page,Interpreter own)
        {
            var several = new List<(Dict? Own,Func<byte[]?> Program,Dict Resources)>();
            foreach (var pattern in trace.Repeated)
                if (looked.Add(pattern)) several.Add((pattern,() => file.Decode(pattern),file.ProgramResources(pattern,page.Resources)));
            foreach (var glyph in trace.Procedures.Keys)
                if (looked.Add(glyph)) several.Add((glyph,() => file.Decode(glyph),file.ProgramResources(glyph,page.Resources,true,trace.Lettering.GetValueOrDefault(glyph))));
            if (several.Count != 0) kept.UnionWith(drawn.Reach(several,own));
            foreach (var run in trace.Runs)
            {
                if (!PageSight.Apart(run)) continue;
                if (run.Owner != null) kept.Add(run.Owner);
                foreach (var mark in run.Marks)
                    if (mark is ContentTrace.ImageMark picture) kept.Add(picture.Image);
            }
        }

        bool Readable(Dict image,PdfPage page) => readable.TryGetValue(image,out bool known) ? known : readable[image] = document.Reader(page,token).Readable(image,page.Resources);

        // What nobody sees of everything the page draws.
        Dictionary<ContentTrace.Mark,Verdict> Judge(ContentTrace trace,PageSight sight)
        {
            var result = new Dictionary<ContentTrace.Mark,Verdict>(ReferenceEqualityComparer.Instance);
            if (Wants(PdfHiddenData.HiddenLayers))
                foreach (var run in trace.Runs)
                    if (!PageSight.Apart(run))
                        foreach (var mark in run.Marks)
                            if (mark.Look is { } look && !layers.Seen(look.Layer)) result[mark] = new() { Whole = PdfHiddenData.HiddenLayers,Layer = layers.Name(look.Layer!) };
            if ((which & Covering) == 0) return result;
            var programs = new Dictionary<ContentTrace.Run,List<ContentOperation>>();
            foreach (var (run,mark) in sight.Marks)
            {
                var why = new Verdict();
                switch (mark)
                {
                    case ContentTrace.TextMark text:
                        var letters = sight.Letters(text);
                        bool some = false, all = true;
                        for (int i = 0; i < letters.Length; i++)
                        {
                            if (!Wants(letters[i])) letters[i] = PdfHiddenData.None;
                            some |= letters[i] != PdfHiddenData.None;
                            all &= letters[i] != PdfHiddenData.None;
                        }
                        if (!some) continue;
                        (why.Parts,why.Whole) = (letters,all ? letters[0] : PdfHiddenData.None);
                        break;
                    case ContentTrace.PathMark path:
                        why.Whole = sight.Path(path,PageSight.Box(path)) & which;
                        if (why.Whole == PdfHiddenData.None && sight.Partly(path))
                        {
                            if (!programs.TryGetValue(run,out var operations))
                            {
                                operations = reader.Operations(run.Data,run.Resources,out bool complete,token);
                                programs[run] = complete ? operations : operations = [];
                            }
                            if (operations.Count != 0) (why.Parts,why.Places) = Figures(operations,path,sight);
                            if (why.Parts?.All(p => p != PdfHiddenData.None) == true) (why.Whole,why.Parts) = (why.Parts[0],null);
                        }
                        if (why.Whole == PdfHiddenData.None && why.Parts == null) continue;
                        break;
                    case ContentTrace.ImageMark picture:
                        (why.Whole,var parts) = sight.Picture(picture,which);
                        if (why.Whole != PdfHiddenData.None) break;
                        if (parts.Count != 0) pieces[mark] = parts;
                        continue;
                    case ContentTrace.ShadingMark { Pattern:null } shading:
                        if ((why.Whole = sight.Shading(shading) & which) == PdfHiddenData.None) continue;
                        break;
                    default: continue;
                }
                result[mark] = why;
            }
            return result;
        }

        // Which figures of a path nobody sees. Null if all of them can be seen.
        (PdfHiddenData[]? Why,(double X,double Y,double R,double T)[]? Places) Figures(List<ContentOperation> operations,ContentTrace.PathMark path,PageSight sight)
        {
            int index = IndexOf(operations,path.At);
            if (index < 0) return default;
            var figures = AreaRemoval.Made(operations,index).Figures;
            if (figures.Count < 2) return default;
            double half = path.Stroke ? path.Width/2 : 0, wide = half*(path.Join == 0 && path.Corners ? Math.Clamp(path.Miter,1,10) : 1);
            var why = new PdfHiddenData[figures.Count];
            var places = new (double,double,double,double)[figures.Count];
            bool some = false;
            for (int i = 0; i < why.Length; i++)
            {
                if ((i & 255) == 0) token.ThrowIfCancellationRequested();
                var (x,y,r,t) = figures[i].Box;
                why[i] = sight.Path(path,ContentTrace.Mapped(path.Ctm,(x-wide,y-wide,r+wide,t+wide))) & which;
                places[i] = ContentTrace.Mapped(path.Ctm,(x-half,y-half,r+half,t+half));
                some |= why[i] != PdfHiddenData.None;
            }
            return some ? (why,places) : default;
        }

        static int IndexOf(List<ContentOperation> operations,int at)
        {
            int low = 0, high = operations.Count;
            while (low < high)
            {
                int middle = (low+high)/2;
                if (operations[middle].End <= at) low = middle+1;
                else high = middle;
            }
            return low < operations.Count && operations[low].Start <= at ? low : -1;
        }

        // The forms of which nobody sees anything where they are drawn.
        HashSet<ContentTrace.Run> Vanished(ContentTrace trace,Dictionary<ContentTrace.Mark,Verdict> verdicts)
        {
            var gone = new HashSet<ContentTrace.Run>();
            // Whether anything of a form is seen, or anything is hidden.
            var states = new Dictionary<ContentTrace.Run,(bool Seen,bool Hidden)>();
            for (int i = trace.Runs.Count-1; i > 0; i--)
            {
                var run = trace.Runs[i];
                if (run.Caller == null || PageSight.Apart(run)) continue;
                var (seen,hidden) = states.GetValueOrDefault(run);
                foreach (var mark in run.Marks)
                {
                    if (!Draws(mark)) continue;
                    if (verdicts.TryGetValue(mark,out var why) && why.Whole != PdfHiddenData.None) hidden = true;
                    else if (mark is not ContentTrace.TextMark text || !Blank(text)) seen = true;
                }
                // One that cannot be read to its end could show more elsewhere.
                if (Wants(PdfHiddenData.HiddenLayers) && !layers.Seen(Scope(run)) || hidden && !seen && Complete(run)) gone.Add(run);
                var above = states.GetValueOrDefault(run.Caller);
                states[run.Caller] = (above.Seen || seen && !gone.Contains(run),above.Hidden || hidden || gone.Contains(run));
            }
            return gone;
        }

        bool Complete(ContentTrace.Run run)
        {
            reader.Operations(run.Data,run.Resources,out bool complete,token);
            return complete;
        }

        // The layers on which all of a form is.
        ContentTrace.Scope? Scope(ContentTrace.Run run) => file.Dictionary(run.Owner?.Get("OC")) is { } layer ? new(layer,run.Around) : run.Around;

        // Choosing a pattern or a clip path shows nothing yet.
        static bool Draws(ContentTrace.Mark mark) => mark is not (ContentTrace.ShadingMark { Pattern:not null } or ContentTrace.PathMark { Unpainted:true });

        static bool Empty(ContentTrace.Letter letter) => letter.Ink == null && string.IsNullOrWhiteSpace(letter.Text);

        // A string of spaces, or an empty one.
        static bool Blank(ContentTrace.TextMark text) => text.Font != null && text.Letters.TrueForAll(Empty);

        void Report(ContentTrace.Mark mark,Verdict why,int page,List<(ContentTrace.TextMark,PdfHiddenData[])> strings)
        {
            if (why.Whole == PdfHiddenData.HiddenLayers)
            {
                found.Reach(why.Whole,page,why.Layer,PageSight.Place(mark));
                return;
            }
            if (why.Whole == PdfHiddenData.CroppedContent || why.Parts?.Contains(PdfHiddenData.CroppedContent) == true) cropped.Add(page);
            switch (mark)
            {
                case ContentTrace.TextMark text: strings.Add((text,why.Parts!)); break;
                case ContentTrace.ImageMark picture:
                    var (x,y,r,t) = PageSight.Place(picture);
                    found.Add(why.Whole,page,"",PdfQuad.Of(new(x,y,r-x,t-y)));
                    break;
                case ContentTrace.PathMark or ContentTrace.ShadingMark:
                    if (why.Parts != null)
                        for (int i = 0; i < why.Parts.Length; i++)
                            if (why.Parts[i] != PdfHiddenData.None) found.Reach(why.Parts[i],page,"",why.Places![i]);
                    if (why.Whole != PdfHiddenData.None) found.Reach(why.Whole,page,"",PageSight.Place(mark));
                    break;
            }
        }

        // What a program draws in one place, with what is hidden there. Only what is hidden everywhere stays noted.
        /// <param name="inner">The forms each of the programs draws.</param>
        void Merge(Program program,ContentTrace.Run run,ILookup<ContentTrace.Run,ContentTrace.Run> inner,Dictionary<ContentTrace.Mark,Verdict> verdicts,HashSet<ContentTrace.Run> gone)
        {
            bool first = !program.Begun;
            program.Begun = true;
            program.Layered |= Wants(PdfHiddenData.HiddenLayers) && run.Layers.Count != 0;
            program.Remarks |= first && Wants(PdfHiddenData.PrivateData) && run.Data.AsSpan().Contains((byte)'%');
            foreach (var shown in run.Marks.Where(Draws).GroupBy(m => m.At))
            {
                program.Draws.Add(shown.Key);
                Hidden? here = null;
                if (shown.First() is ContentTrace.TextMark text)
                {
                    var strings = shown.OfType<ContentTrace.TextMark>().ToArray();
                    if (strings.FirstOrDefault(verdicts.ContainsKey) is { } hidden)
                    {
                        here = new() { Mark = text,Strings = [],Why = { Layer = verdicts[hidden].Layer } };
                        foreach (var one in strings)
                            here.Strings[one.Part] = (one,!verdicts.TryGetValue(one,out var some) ? new PdfHiddenData[one.Letters.Count] : some.Parts ?? Enumerable.Repeat(some.Whole,one.Letters.Count).ToArray());
                    }
                    else if (strings.All(Blank)) program.Spaces[shown.Key] = strings;
                }
                else if (verdicts.TryGetValue(shown.First(),out var why)) here = new() { Mark = shown.First(),Why = why };
                Note(shown.Key,here);
            }
            foreach (var form in inner[run])
            {
                program.Draws.Add(form.At);
                Note(form.At,gone.Contains(form) ? new() { Why = { Whole = PdfHiddenData.All },Inside = Everything(form) } : null);
                if (!gone.Contains(form) && Text(form,16)) program.Touched[form.At] = form.Owner!;
            }

            bool Text(ContentTrace.Run form,int depth) => form.Marks.Exists(m => m is ContentTrace.TextMark && verdicts.ContainsKey(m)) || depth > 0 && inner[form].Any(f => Text(f,depth-1));

            List<(ContentTrace.Mark,Verdict)> Everything(ContentTrace.Run form)
            {
                var all = new List<(ContentTrace.Mark,Verdict)>();
                var open = new Stack<ContentTrace.Run>([form]);
                while (open.TryPop(out var next))
                {
                    if (next.Owner != null) left.Add(next.Owner);
                    foreach (var mark in next.Marks)
                    {
                        if (verdicts.TryGetValue(mark,out var why)) all.Add((mark,why));
                        if (mark is ContentTrace.ImageMark { Image: { Number:not null } image }) left.Add(image);
                    }
                    foreach (var below in inner[next]) open.Push(below);
                }
                return all;
            }

            void Note(int at,Hidden? here)
            {
                if (first)
                {
                    if (here != null) program.Operators[at] = here;
                }
                else if (program.Operators.TryGetValue(at,out var before) && (here == null || !Common(before,here))) program.Operators.Remove(at);
            }
        }

        // What is hidden in two places. False if this is nothing.
        static bool Common(Hidden before,Hidden here)
        {
            if (before.Strings != null)
            {
                if (here.Strings == null) return false;
                foreach (var (part,(_,why)) in before.Strings)
                {
                    bool known = here.Strings.TryGetValue(part,out var other) && other.Why.Length == why.Length;
                    for (int i = 0; i < why.Length; i++)
                        if (!known || other.Why[i] == PdfHiddenData.None) why[i] = PdfHiddenData.None;
                }
                return before.Strings.Values.Any(s => s.Why.Any(w => w != PdfHiddenData.None));
            }
            if (here.Why.Whole != PdfHiddenData.None) return true;
            if (here.Why.Parts is not { } parts) return false;
            if (before.Why.Whole != PdfHiddenData.None)
            {
                (before.Why.Whole,before.Why.Parts) = (PdfHiddenData.None,parts);
                return true;
            }
            if (before.Why.Parts is not { } own || own.Length != parts.Length) return false;
            for (int i = 0; i < own.Length; i++)
                if (parts[i] == PdfHiddenData.None) own[i] = PdfHiddenData.None;
            return own.Any(w => w != PdfHiddenData.None);
        }

        // Take out of a form what nobody sees. If an annotation shows it as well, or a pattern, somebody can.
        void Finish(Program form)
        {
            if (form.Done) return;
            form.Done = true;
            // Those it draws come first.
            foreach (var below in form.Touched.Values)
                if (forms.TryGetValue(below,out var other)) Finish(other);
            if (!kept.Contains(form.Owner!) && form.Owner!.ExplicitCryptFilter == null)
            {
                token.ThrowIfCancellationRequested();
                using var part = file.Part();
                var strings = new List<(ContentTrace.TextMark,PdfHiddenData[])>();
                if (form.Operators.Count+form.Touched.Count != 0 || form.Layered || form.Remarks) Finish(form,file.Decode(form.Owner!),strings);
                if (strings.Count != 0) found.Letters(form.Page,strings);
            }
            form.Operators.Clear();
            form.Spaces.Clear();
        }

        void Finish(Program program,byte[] data,List<(ContentTrace.TextMark,PdfHiddenData[])> strings)
        {
            foreach (var (at,form) in program.Touched.ToArray())
                if (!shortened.Contains(form)) program.Touched.Remove(at);
            if (program.Operators.Count == 0 && program.Touched.Count == 0 && !program.Layered && !program.Remarks) return;
            var operations = reader.Operations(data,program.Resources,out bool complete,token);
            // Nobody knows what another program makes of the rest.
            if (!complete) return;
            var edit = new ProgramEdit(new(data,program.Resources,program.Owner,program.Owner == null ? "Page" : "Form",null,0),operations,new(objects,program.Resources));
            var done = new HashSet<int>();
            if (program.Layered) Sections(program,edit,done);
            foreach (var (at,hidden) in program.Operators)
            {
                if (hidden.Strings != null)
                    foreach (var one in hidden.Strings.Values)
                        if (one.Why.Contains(PdfHiddenData.HiddenLayers)) found.Reach(PdfHiddenData.HiddenLayers,program.Page,hidden.Why.Layer,PageSight.Place(one.Text));
                        else Report(one.Text,new() { Parts = one.Why },program.Page,strings);
                else if (hidden.Mark != null) Report(hidden.Mark,hidden.Why,program.Page,strings);
                foreach (var (mark,why) in hidden.Inside ?? []) Report(mark,why,program.Page,strings);
                if (edit.IndexOf(at) is var index && !done.Contains(index)) Remove(edit,index,hidden,done);
            }
            Contents(program,edit,done);
            if (program.Owner != null && (program.Touched.Count != 0 || program.Operators.Values.Any(h => h.Strings != null || h.Mark == null))) shortened.Add(program.Owner);
            bool remarks = program.Remarks && edit.Commented;
            if (remarks) found.Add(PdfHiddenData.PrivateData,program.Page,"Remarks in the program of the page");
            if (edit.Changed || remarks) Write(program,edit);
        }

        void Write(Program program,ProgramEdit edit)
        {
            var next = edit.Build();
            Reference target;
            if (program.Owner == null)
            {
                target = file.ReferenceTo(document.Page(program.Page).Page);
                objects.Set(target,"Contents",next.AsSpan().IndexOfAnyExcept("\0\t\n\f\r "u8) < 0 ? null : objects.Add(PageOverlay.Stream(next)));
            }
            else objects.Rewrite(target = file.ReferenceTo(program.Owner),next);
            if (edit.Changed) changed.Add(program.Page);
            if (edit.Names.Changed) objects.Set(target,"Resources",objects.Add(edit.Names.Entries));
            // What it named before and does not any more.
            HashSet<(string Category,string Name)> before = [], after = [];
            ProgramEdit.Used(edit.Operations,before);
            ProgramEdit.Used(reader.Operations(next,program.Resources,out _,token),after);
            foreach (var (category,name) in before.Except(after))
                foreach (var list in new[] { program.Resources,edit.Names.Entries }.Select(r => objects.Dictionary(r.Get(category))).Distinct())
                {
                    if (list?.ContainsKey(name) != true) continue;
                    if (!unnamed.TryGetValue(list,out var all)) unnamed[list] = all = new(StringComparer.Ordinal);
                    all.Add(name);
                }
        }

        void Remove(ProgramEdit edit,int index,Hidden hidden,HashSet<int> done)
        {
            done.Add(index);
            if (hidden.Strings != null)
            {
                edit.Replace(index,AreaRemoval.Shown(edit,index,hidden.Strings.ToDictionary(s => s.Key,s => (s.Value.Text,Array.ConvertAll(s.Value.Why,w => w != PdfHiddenData.None)))));
                return;
            }
            if (hidden.Mark is ContentTrace.ImageMark { Image: { Number:not null } image }) left.Add(image);
            if (hidden.Mark is not ContentTrace.PathMark path)
            {
                edit.Remove(index);
                return;
            }
            if (hidden.Why.Whole != PdfHiddenData.None && path.Clip != null)
            {
                edit.Replace(index,"n");
                return;
            }
            var (places,figures) = AreaRemoval.Made(edit.Operations,index);
            var program = new StringBuilder();
            if (hidden.Why.Whole == PdfHiddenData.None)
            {
                if (hidden.Why.Parts is not { } why || why.Length != figures.Count) return;
                PathCutting.Append(program,figures.Where((_,i) => why[i] == PdfHiddenData.None));
                // The figures say themselves whether they are closed.
                program.Append(edit.Operations[index].Name switch { "s" => "S", "b" => "B", "b*" => "B*", var name => name }).Append('\n');
            }
            foreach (int place in places) edit.Remove(place);
            edit.Replace(index,program.ToString());
        }

        // 8.11.3.2. What stands between the marks of a layer that nobody sees goes with them.
        void Sections(Program program,ProgramEdit edit,HashSet<int> done)
        {
            var operations = edit.Operations;
            var around = new Stack<ContentTrace.Scope?>();
            ContentTrace.Scope? scope = null;
            bool text = false;
            for (int i = 0; i < operations.Count; i++)
            {
                switch (operations[i].Name)
                {
                    case "BT": text = true; continue;
                    case "ET": text = false; continue;
                    case "EMC": if (around.Count != 0) scope = around.Pop(); continue;
                    case "BMC": around.Push(scope); continue;
                    case "BDC": break;
                    default: continue;
                }
                around.Push(scope);
                if (operations[i].Operands is not ["OC",string name] || file.Dictionary(file.Dictionary(program.Resources.Get("Properties"))?.Get(name)) is not { } layer) continue;
                scope = new(layer,scope);
                if (layers.Seen(scope) || Closing(operations,i) is not int end) continue;
                foreach (var op in operations[i..end])
                    if (op.Name == "Do" && op.Operands is [string item] && file.Dictionary(file.Dictionary(program.Resources.Get("XObject"))?.Get(item)) is { Number:not null } target) left.Add(target);
                var cuts = new List<(int From,int To,string Text)>();
                if (Cut(operations,i,end,text,cuts))
                {
                    int next = i;
                    foreach (var (from,to,rest) in cuts)
                    {
                        while (next <= end && operations[next].Start < from) next++;
                        for (int first = next; next <= end && operations[next].End <= to; next++)
                        {
                            edit.Replace(next,next == first ? rest : "");
                            done.Add(next);
                        }
                    }
                }
                else
                {
                    // What it shows goes one by one, because the text behind it goes on from there.
                    edit.Remove(i);
                    edit.Remove(end);
                    continue;
                }
                for (int k = i; k <= end; k++) done.Add(k);
                scope = around.Pop();
                for (; i < end; i++)
                    if (operations[i].Name is "BT" or "ET") text = operations[i].Name == "BT";
            }
        }

        // 14.6. The marks around what is gone. Tags must not lead to something that says nothing.
        void Contents(Program program,ProgramEdit edit,HashSet<int> done)
        {
            if (done.Count == 0 && program.Touched.Count == 0) return;
            var owner = program.Owner ?? document.Page(program.Page).Page;
            int? key = objects.Natural(owner.Get("StructParents"));
            var gone = new HashSet<int>();
            var draws = new Dictionary<int,int>();
            foreach (int at in program.Draws) draws[edit.IndexOf(at)] = at;
            // What stood between two marks, what is left of it, and whether anything has been taken out.
            var open = new Stack<(int Begin,int First,bool Had,bool Left,bool Less)>();
            var idle = new List<int>();
            for (int i = 0; i < edit.Operations.Count; i++)
            {
                var name = edit.Operations[i].Name;
                if (name is "BDC" or "BMC")
                {
                    open.Push((i,idle.Count,false,false,false));
                    continue;
                }
                if (draws.TryGetValue(i,out int at) && open.TryPop(out var around))
                {
                    var hidden = program.Operators.GetValueOrDefault(at);
                    if (program.Spaces.ContainsKey(at) && !done.Contains(i)) idle.Add(i);
                    else
                        around = around with
                        {
                            Had = true,Left = around.Left || !done.Contains(i) || hidden?.Nothing == false,
                            // What letters a picture hides is said nowhere.
                            Less = around.Less || program.Touched.ContainsKey(at) || hidden != null && (hidden.Mark == null || hidden.Strings != null)
                        };
                    open.Push(around);
                }
                if (name != "EMC" || !open.TryPop(out var part)) continue;
                bool cut = edit.IsReplaced(part.Begin);
                if (part.Had && !part.Left || cut)
                {
                    // Spaces alone are nothing either.
                    foreach (int space in idle[part.First..]) Clear(space);
                    idle.RemoveRange(part.First,idle.Count-part.First);
                    if (Said(part.Begin)?.Get("MCID") is { } own && objects.Natural(own) is int content) gone.Add(content);
                    if (!cut) edit.Remove(part.Begin);
                    if (!edit.IsReplaced(i)) edit.Remove(i);
                }
                else if (part.Less) Shorten(part.Begin);
                if (open.TryPop(out var above)) open.Push(above with { Had = above.Had || part.Had,Left = above.Left || part.Left,Less = above.Less || part.Less });
            }
            if (key is int number && gone.Count != 0) emptied.Add((file.ReferenceTo(owner),number,gone));

            void Clear(int index) => edit.Replace(index,AreaRemoval.Shown(edit,index,program.Spaces[draws[index]].ToDictionary(t => t.Part,t => (t,Enumerable.Repeat(true,t.Letters.Count).ToArray()))));

            Dict? Said(int index) => edit.Operations[index] is { Name:"BDC",Operands:[string,{ } raw] } ? objects.Dictionary(raw is string name ? edit.Names.Get("Properties",name) : raw) : null;

            // What is said in place of the letters says those that are gone as well.
            void Shorten(int index)
            {
                if (Said(index) is not { } list) return;
                if (key is int number && objects.Natural(list.Get("MCID")) is int content) partly.Add((number,content));
                if (!list.ContainsKey("ActualText") && !list.ContainsKey("E") || edit.IsReplaced(index)) return;
                var other = ObjectPlan.Copy(list,"ActualText","E");
                bool named = edit.Operations[index].Operands[1] is string;
                edit.Replace(index,PdfFile.PdfName((string)edit.Operations[index].Operands[0]!)+" "+
                    (named || other.Count > 8 || !ContentEditor.Direct(other) ? edit.Names.Use("Properties",objects.Add(other),"MC") : ProgramEdit.Written(other))+" BDC");
            }
        }

        // The parts of a picture nobody sees where it is drawn.
        void Picture(ContentTrace.ImageMark picture,ContentTrace.Run run,int page)
        {
            if (picture.Image.Number == null || !Wants(PdfHiddenData.CoveredContent|PdfHiddenData.CroppedContent)) return;
            var parts = pieces.GetValueOrDefault(picture) ?? [];
            bool first = !pictures.TryGetValue(picture.Image,out var shown);
            if (first) pictures[picture.Image] = shown = new(page,run.Resources) { Parts = parts,Ctm = picture.Ctm };
            shown!.Pages.Add(page);
            if (Math.Abs(picture.Ctm.A*picture.Ctm.D-picture.Ctm.B*picture.Ctm.C) > Math.Abs(shown.Ctm.A*shown.Ctm.D-shown.Ctm.B*shown.Ctm.C)) shown.Ctm = picture.Ctm;
            if (first || shown.Parts!.Count == 0) return;
            shown.Parts = shown.Parts.SelectMany(a => parts.Select(b => (Area:a.Area.Common(b.Area),a.Why))).Where(p => p.Area != null).Select(p => (p.Area!,p.Why)).Take(1000).ToList();
        }

        void Blank(Dict image,Shown shown)
        {
            if (shown.Parts!.Count == 0 || kept.Contains(image) || image.ContainsKey("Alternates") || image.ExplicitCryptFilter != null) return;
            token.ThrowIfCancellationRequested();
            using var part = file.Part();
            var own = document.Reader(document.Page(shown.Pages.First()),token);
            var some = own.Shows(image,shown.Resources,shown.Parts.ConvertAll(p => p.Area),shown.Ctm);
            var areas = shown.Parts.Where((_,i) => some[i]).ToArray();
            if (areas.Length == 0) return;
            var rest = own.Blanked(objects,image,shown.Resources,areas.Select(a => a.Area).ToArray(),shown.Ctm,out _);
            if (rest == null || rest == image) return;
            objects.Become(file.ReferenceTo(image),rest);
            foreach (var kind in areas.GroupBy(a => a.Why))
            {
                var box = ContentTrace.Nothing;
                foreach (var (area,_) in kind)
                    if (ConvexArea.Around([(0,0),(1,0),(1,1),(0,1)])!.Common(area) is { } inside)
                        foreach (var corner in inside.Corners)
                        {
                            var (x,y) = shown.Ctm.Map(corner);
                            box = ContentTrace.Around(box,x,y);
                        }
                if (box.R > box.X) found.Add(kind.Key,shown.Pages.First(),"",PdfQuad.Of(new(box.X,box.Y,box.R-box.X,box.T-box.Y)));
                if (kind.Key == PdfHiddenData.CroppedContent) cropped.UnionWith(shown.Pages);
            }
        }

        // 14.11.2. Nothing leads back to what lay beyond the edges of a page.
        void Crop(int number)
        {
            var page = document.Page(number);
            var id = file.ReferenceTo(page.Page);
            var (media,crop) = (page.MediaBox,page.CropBox);
            if (media[0] < crop[0]-.001 || media[1] < crop[1]-.001 || media[2] > crop[2]+.001 || media[3] > crop[3]+.001)
            {
                objects.Set(id,"MediaBox",crop.Select(v => (object?)v).ToArray());
                changed.Add(number);
            }
            foreach (string key in new[] { "BleedBox","TrimBox","ArtBox" })
            {
                if (file.Rectangle(page.Page.Get(key)) is not [var x,var y,var r,var t]) continue;
                double[] rest = [Math.Max(x,crop[0]),Math.Max(y,crop[1]),Math.Min(r,crop[2]),Math.Min(t,crop[3])];
                if (rest is [var a,var b,var c,var d] && a == x && b == y && c == r && d == t) continue;
                objects.Set(id,key,rest[2] > rest[0] && rest[3] > rest[1] ? rest.Select(v => (object?)v).ToArray() : null);
            }
        }

        // 14.5. What a program has kept of a page for itself shows what was there.
        void Outdate(PdfPage page)
        {
            var id = file.ReferenceTo(page.Page);
            if (page.Page.ContainsKey("PieceInfo")) objects.Set(id,"PieceInfo",null);
            if (page.Page.ContainsKey("LastModified")) objects.Set(id,"LastModified",InfoStamp(DateTime.UtcNow));
        }
    }

    /// <summary>8.11. Which layers of a document somebody can see without changing the settings of a viewer: on the screen or on
    /// paper, at some size, in some language.</summary>
    sealed class HiddenLayers
    {
        readonly PdfDocument document;
        // Whether they are on depends on something nobody knows here.
        readonly HashSet<Dict> open = [];
        readonly Dictionary<Dict,bool> free = new(ReferenceEqualityComparer.Instance);

        /// <param name="fates">If it has been decided about some layers, nothing else matters than that.</param>
        internal HiddenLayers(PdfDocument document,LayerFates? fates = null)
        {
            this.document = document;
            Fates = fates;
            Told.UnionWith(document.layerObjects.Where(l => l.Number != null && fates?.Of(document.file.ReferenceTo(l)) != null));
            var on = document.InitialLayers();
            if (document.layerConfigs.Count != 0) document.ApplyUsage(document.layerConfigs[0],"View",on);
            var printed = document.InitialLayers();
            printed.Clear();
            printed.UnionWith(on);
            if (document.layerConfigs.Count != 0)
            {
                document.ApplyUsage(document.layerConfigs[0],"Print",printed);
                foreach (var raw in document.file.Array(document.layerConfigs[0].Get("AS")))
                    if (document.file.Dictionary(raw) is { } rule && document.file.Array(rule.Get("Category")).Any(c => document.file.Name(c) is "Zoom" or "Language" or "User"))
                        open.UnionWith(document.file.Array(rule.Get("OCGs")).Select(document.file.Dictionary).OfType<Dict>());
            }
            Screen = new(document.file,document.fonts,on,document.pages[0],_ => null);
            Paper = new(document.file,document.fonts,printed,document.pages[0],_ => null);
        }

        /// <summary>What says whether something is shown, and whether it is printed.</summary>
        internal Interpreter Screen { get; }
        internal Interpreter Paper { get; }

        internal LayerFates? Fates { get; }

        /// <summary>Layers nobody sees that have been named to the user.</summary>
        internal HashSet<Dict> Told { get; } = [];

        /// <summary>Whether something on these layers can be seen.</summary>
        internal bool Seen(ContentTrace.Scope? scope) => Views(scope) is (true,_) or (_,true);

        internal (bool Shown,bool Printed) Views(ContentTrace.Scope? scope)
        {
            bool shown = true, printed = true;
            if (Fates != null)
            {
                for (var at = scope; at != null; at = at.Outer)
                    if (Fates.Of(at.Layer) == false) return (false,false);
                return (true,true);
            }
            for (var at = scope; at != null && (shown || printed); at = at.Outer)
            {
                if (Free(at.Layer)) continue;
                shown &= Screen.Visible(at.Layer);
                printed &= Paper.Visible(at.Layer);
            }
            return (shown,printed);
        }

        internal bool Seen(Dict layer) => Seen(new ContentTrace.Scope(layer,null));

        // 8.11.2.2. Also through what says how several layers belong together.
        bool Free(Dict layer)
        {
            if (open.Count == 0) return false;
            return free.TryGetValue(layer,out bool known) ? known : free[layer] = Groups(layer).Any(open.Contains);
        }

        /// <summary>The layers themselves behind what a program names.</summary>
        internal IEnumerable<Dict> Groups(Dict layer)
        {
            var file = document.file;
            var pending = new Stack<object?>([layer]);
            for (int i = 0; i < 10_000 && pending.TryPop(out var raw); i++)
                switch (file.Resolve(raw))
                {
                    case Dict d when file.Name(d.Get("Type")) == "OCMD":
                        pending.Push(d.Get("VE"));
                        pending.Push(d.Get("OCGs"));
                        break;
                    case Dict d: yield return d; break;
                    case object?[] several: foreach (var item in several) pending.Push(item); break;
                }
        }

        /// <summary>The same for something as it is planned.</summary>
        internal IEnumerable<Reference> Groups(PdfFile.PlannedObjects objects,Dict layer)
        {
            var pending = new Stack<object?>([layer.Number == null ? layer : document.file.ReferenceTo(layer)]);
            for (int i = 0; i < 10_000 && pending.TryPop(out var raw); i++)
                switch (objects.Resolve(raw))
                {
                    case Dict d when objects.Name(d.Get("Type")) == "OCMD":
                        pending.Push(d.Get("VE"));
                        pending.Push(d.Get("OCGs"));
                        break;
                    case Dict when raw is Reference r: yield return objects.Final(r); break;
                    case object?[] several: foreach (var item in several) pending.Push(item); break;
                }
        }

        /// <summary>What the innermost of the layers is called that nobody sees.</summary>
        internal string Name(ContentTrace.Scope scope)
        {
            var at = scope;
            while (at.Outer != null && Seen(at.Layer)) at = at.Outer;
            if (names.TryGetValue(at.Layer,out var known)) return known;
            var groups = Groups(at.Layer).Distinct().ToArray();
            // Of those that are decided only they go.
            if (Fates == null) Told.UnionWith(groups);
            return names[at.Layer] = string.Join(", ",groups.Select(g => document.file.Text(g.Get("Name"))).Where(n => n.Length != 0).Distinct());
        }

        readonly Dictionary<Dict,string> names = new(ReferenceEqualityComparer.Instance);
    }
}
