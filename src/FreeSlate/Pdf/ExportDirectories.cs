using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    internal sealed partial class ExportNavigation
    {
        internal int? Names { get; private set; }
        internal int? LegacyDestinations { get; private set; }
        internal int? Labels { get; private set; }

        readonly Dictionary<(string Key,bool Name),object?[]> named = [];
        readonly List<int> selection = [];

        // Pass only newly constructed PDF values here. Names and byte strings
        // have different encodings, lookup rules and key spaces.
        static string Syntax(object? value)
        {
            using var bytes = new MemoryStream();
            new PdfFile.ValueWriter(bytes).Write(value);
            return Encoding.ASCII.GetString(bytes.GetBuffer(),0,(int)bytes.Length);
        }

        // Table 151 in PDF 1.7 and Table 149 in 2.0. The viewer tolerates
        // missing operands. A new copy must not invent a target on that basis.
        PdfDestination? Explicit(object? value,bool structure = false)
        {
            if (reader.Resolve(value) is not object?[] { Length: >= 2 } items ||
                items[0] is not Reference || reader.Resolve(items[1]) is not string mode ||
                items.Length != DestinationLength(mode)) return null;
            for (int i = 2; i < items.Length; i++)
            {
                object? number = reader.Resolve(items[i]);
                if (number == null && items[i] == null && mode != "FitR") continue;
                if (number is not double n || !double.IsFinite(n) || mode == "XYZ" && i == 4 && n < 0) return null;
            }
            if (!structure && reader.Dictionary(items[0]) is { } page && source.numbers.TryGetValue(page,out int index))
                return source.View(items,index);
            return source.StructureDestination(items);
        }

        object?[]? Project(PdfDestination? target)
        {
            if (target == null || !included.TryGetValue(target.Page,out var output)) return null;
            var m = output.ToPdf.Then(output.Input.Transform);
            bool swap = output.Input.Rotation is 90 or 270;
            double? x = swap ? target.Top * m.C + m.E : target.Left * m.A + m.E;
            double? y = swap ? target.Left * m.B + m.F : target.Top * m.D + m.F;
            var page = new Reference(output.Id,0);
            object?[]? result;
            if (target.Mode == "FitR" && target.Left is double l && target.Right is double r &&
                target.Bottom is double b && target.Top is double t)
            {
                var a = Point(m,l,b);
                var z = Point(m,r,t);
                if (a.X == z.X || a.Y == z.Y) return null;
                result = [page,"FitR",Math.Min(a.X,z.X),Math.Min(a.Y,z.Y),Math.Max(a.X,z.X),Math.Max(a.Y,z.Y)];
            }
            else
            {
                // A missing coordinate means to keep that axis. A quarter turn
                // moves it to the other axis, even when the operand is null.
                result = target.Mode switch
                {
                    "Fit" or "FitB" => [page,target.Mode],
                    "XYZ" => [page,"XYZ",x,y,target.Zoom],
                    "FitH" => [page,swap ? "FitV" : "FitH",swap ? x : y],
                    "FitV" => [page,swap ? "FitH" : "FitV",swap ? y : x],
                    "FitBH" => [page,swap ? "FitBV" : "FitBH",swap ? x : y],
                    "FitBV" => [page,swap ? "FitBH" : "FitBV",swap ? y : x],
                    _ => null
                };
            }
            if (result != null)
                foreach (var value in result)
                    if (value is double n && (!double.IsFinite(n) || Math.Abs(n) > 1e15)) return null;
            return result;
        }

        object?[]? Lookup(object? raw) => reader.Resolve(raw) switch
        {
            string name => named.GetValueOrDefault((name,true)),
            byte[] key => named.GetValueOrDefault((Encoding.Latin1.GetString(key),false)),
            object?[] items => Project(Explicit(items)),
            _ => null
        };

        string? Destination(Dict owner,int? pageNumber = null)
        {
            object?[]? view;
            if (owner.Get("Dest") is { } direct)
            {
                if (owner.Get("A") != null) return null;
                view = Lookup(direct);
            }
            else if (reader.Dictionary(owner.Get("A")) is { Stream:null } action)
            {
                if (action.Get("F") != null) return null;
                switch (reader.Name(action.Get("S")))
                {
                    case "GoTo":
                        var preferred = Explicit(action.Get("SD"),true);
                        view = preferred == null ? Lookup(action.Get("D")) : Project(preferred);
                        break;
                    case "Named":
                    case "GoToDp":
                        view = Project(source.ActionDestination(action,pageNumber));
                        break;
                    default: return null;
                }
            }
            else return null;
            return view == null ? null : "/Dest "+Syntax(view);
        }

        void Directories()
        {
            // Reserve all lookup tree nodes before creating any outline or
            // annotation objects. No source reference survives this pass.
            var plan = new ObjectPlan(firstId);
            var legacy = new Dict();
            var strings = new List<(byte[] Key,object Value)>();
            long budget = remaining;
            foreach (var (key,definition) in source.destinations)
            {
                cancel.ThrowIfCancellationRequested();
                if (source.ambiguousDestinations.Contains(key)) continue;
                var resolved = reader.Resolve(definition);
                if (resolved is Dict d && (d.Stream != null ||
                    reader.Resolve(d.Get("S")) is not (null or "GoTo") || d.Get("F") != null)) continue;
                var dest = resolved is Dict dictionary ?
                    Explicit(dictionary.Get("SD"),true) ?? Explicit(dictionary.Get("D")) : Explicit(resolved);
                if (Project(dest) is not { } target) continue;
                named.Add(key,target);
                if ((budget -= key.Key.Length*2L+48) < 0 || named.Count > 250_000)
                    throw new InvalidDataException("PDF destination directory limit.");
                if (key.Name)
                {
                    if (key.Key.Length > (modern ? 16384 : 127) || key.Key.Contains('\0')) continue;
                    if (!modern && legacy.Count >= 4095)
                        throw new InvalidDataException("PDF 1.7 destination dictionary limit.");
                    legacy.Add(key.Key,target);
                }
                else if (modern || key.Key.Length <= 32767)
                    strings.Add((Encoding.Latin1.GetBytes(key.Key),target));
            }
            if (legacy.Count > 0) LegacyDestinations = plan.Add(legacy).Id;
            if (strings.Count > 0)
            {
                var tree = plan.Add(PdfFile.MakeNameTree(plan,strings));
                Names = plan.Add(new Dict { ["Dests"] = tree }).Id;
            }
            if (reader.Catalog.Get("PageLabels") != null) PageLabels(plan,ref budget);
            foreach (var added in plan.Added)
            {
                cancel.ThrowIfCancellationRequested();
                Store(Reserve(),Syntax(added));
            }
        }

        void PageLabels(ObjectPlan plan,ref long budget)
        {
            var entries = new List<(int Key,object Value)>();
            int previousIndex = -2, previousPage = 0;
            for (int i=0;i<selection.Count;i++)
            {
                cancel.ThrowIfCancellationRequested();
                int number = selection[i];
                int index = source.LabelIndex(number);
                if (i > 0 && previousIndex == index && previousPage+1 == number)
                {
                    previousPage = number;
                    continue;
                }
                var item = new Dict();
                var label = index < 0 ? null : source.labels.Values[index];
                string style = label == null ? "D" : reader.Name(label.Get("S"));
                var value = label == null ? number : source.LabelNumber(label,number,index);
                string prefix = reader.Text(label?.Get("P"));
                if (style is "D" or "r" or "R" or "a" or "A")
                {
                    item["S"] = style;
                    if (value != 1) item["St"] = value <= int.MaxValue ? (object)(int)value :
                        PdfFile.BoxInteger(value);
                }
                else if (style.Length > 0)
                {
                    // A nonstandard range can still be kept as
                    // a literal display label, one separate range per page.
                    prefix = new PdfPageLabel(prefix,style,value).Display();
                    index = -2;
                }
                byte[] text = PdfFile.TextBytes(prefix);
                if ((budget -= text.Length*2L+16) < 0 || !modern && text.Length > 32767)
                    throw new InvalidDataException("PDF page label size limit.");
                if (text.Length != 0) item["P"] = text;
                entries.Add((i,item));
                previousIndex = index;
                previousPage = number;
            }
            if (entries.Count > 0) Labels = plan.Add(PdfFile.MakeNumberTree(plan,entries)).Id;
        }
    }
}
