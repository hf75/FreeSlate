using System.Globalization;
using System.Text;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Pdf;
using Letter = FreeSlate.Pdf.PageReading.Letter;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>Traces the looks of the fields above the page, and tells what the box of each field draws that somebody can fill out. One that shows nothing
        /// yet draws a letter here, so that it has a place among the others.</summary>
        List<FlowControl> TraceControls(Interpreter reader,PdfPage page,int number,IReadOnlyList<(Matrix Place,Dict Look,int Index)> looks,CancellationToken token)
        {
            // A password is not to be read. Turned text has no place in a line.
            var open = ReadControls(number,current:true).Where(c => c is PdfTextField { Password:false } or PdfComboBox or PdfListBox or PdfCheckBox or PdfRadioButton && c.Rotation == 0 && c.Area is { Width:>2, Height:>2 })
                .ToDictionary(c => c.Index);
            var (result,fonts) = (new List<FlowControl>(),new Dictionary<string,Dict>());
            foreach (var (place,look,index) in looks)
            {
                token.ThrowIfCancellationRequested();
                int before = reader.Trace!.Runs.Count;
                reader.TraceLooks((place,look));
                if (open.Remove(index,out var control)) Add(control,reader.Trace.Runs.Skip(before).SelectMany(r => r.Marks));
            }
            foreach (var control in open.Values.OrderBy(c => c.Index))
                if (control.Visibility is PdfFieldVisibility.Everywhere or PdfFieldVisibility.ScreenOnly) Add(control,[]);
            return result;

            void Add(PdfFormControl control,IEnumerable<ContentTrace.Mark> drawn)
            {
                var own = new FlowControl(control,[.. drawn]);
                result.Add(own);
                if (own.Marks.OfType<ContentTrace.TextMark>().Any(t => !t.Hidden && t.Look?.Blank != true && t.Letters.Exists(l => l.Ink != null && !string.IsNullOrWhiteSpace(l.Text)))) return;
                own.Empty = true;
                var (area,format) = (control.Area,control.Format);
                bool several = control is PdfTextField { Multiline:true } or PdfListBox;
                // 12.7.4.3. Without a size it is as large as fits.
                double size = Math.Clamp(format.Size > 0 ? format.Size : several ? 12 : Math.Min(12,.72*area.Height),2,72);
                string family = format.Font.Contains("Courier",StringComparison.OrdinalIgnoreCase) ? "Courier" : format.Font.Contains("Times",StringComparison.OrdinalIgnoreCase) ? "Times-Roman" : "Helvetica";
                if (!fonts.TryGetValue(family,out var font)) fonts[family] = font = new() { ["Type"] = "Font",["Subtype"] = "Type1",["BaseFont"] = family,["Encoding"] = "WinAnsiEncoding" };
                double level = several ? area.Top+Math.Min(area.Height,1.2*size+2) : area.Top+area.Height/2+.33*size;
                int seen = reader.Trace!.Runs.Count;
                reader.TraceLetter(font,size,area.Left+2,level,format.Color);
                own.Marks.UnionWith(reader.Trace.Runs.Skip(seen).SelectMany(r => r.Marks));
            }
        }
    }
}

namespace FreeSlate.Pdf
{
    /// <summary>A box of a form, and what it draws on the page.</summary>
    sealed class FlowControl(PdfFormControl control,HashSet<ContentTrace.Mark> marks)
    {
        internal readonly PdfFormControl Control = control;
        internal readonly HashSet<ContentTrace.Mark> Marks = marks;
        internal bool Empty;
        internal (double X,double Y,double R,double T) Box => Control.Area is var a ? (a.Left,a.Top,a.Left+a.Width,a.Top+a.Height) : default;
    }

    /// <summary>A field of a form in a line of text.</summary>
    /// <param name="Shown">What it says, with its lines.</param>
    /// <param name="Blanks">How many spaces are as wide as an empty one.</param>
    /// <param name="Lined">Whether it stands on a line of the text.</param>
    /// <param name="Sign">How large the letter is that shows a box to tick.</param>
    sealed record FlowField(PdfFormControl Control,string Shown,int Blanks,bool Lined,double Sign)
    {
        /// <summary>How much further apart its letters are than usual.</summary>
        internal double Apart { get; init; }

        /// <summary>The fields of a page as what stands in its lines, and the formulas that have nothing to do with them.</summary>
        internal static List<PageReading.Inset> Insets(PageReading reading,ContentTrace trace,IReadOnlyList<FlowControl> controls,IReadOnlyList<PageReading.Inset> formulas)
        {
            var owners = new Dictionary<ContentTrace.Mark,FlowControl>(ReferenceEqualityComparer.Instance);
            foreach (var control in controls)
                foreach (var mark in control.Marks) owners[mark] = control;
            var letters = reading.Letters.Where(l => owners.ContainsKey(l.Mark)).ToLookup(l => owners[l.Mark]);
            Letter[] page = [.. reading.Letters.Where(l => !l.Blank && !owners.ContainsKey(l.Mark) && l.DirX > .999)];
            var taken = new HashSet<Letter>();
            var result = new List<PageReading.Inset>();
            foreach (var control in controls)
            {
                Letter[] own = [.. letters[control]], seen = [.. own.Where(l => !l.Blank)];
                if (seen.Length == 0 || Array.Exists(seen,l => l.DirX < .999)) continue;
                result.Add(control.Control is PdfCheckBox or PdfRadioButton ? Ticked(control,own) : Written(control,own,seen));
            }
            result.AddRange(formulas.Where(f => !f.Letters.Any(l => owners.ContainsKey(l.Mark) || taken.Contains(l))));
            return result;

            // What stands beside the box on the same line, so that both have the same height.
            Letter? Beside((double X,double Y,double R,double T) box,double far)
            {
                Letter? best = null;
                double least = far;
                foreach (var letter in page)
                {
                    if (letter.Y < box.Y+.3*(box.T-box.Y) || letter.Y > box.T+.35*(box.T-box.Y) || letter.Y-.5*letter.Size > box.T || taken.Contains(letter)) continue;
                    double away = Math.Max(letter.X-box.R,box.X-letter.X-letter.Advance);
                    if (away < least) (best,least) = (letter,away);
                }
                return best;
            }

            PageReading.Inset Ticked(FlowControl control,Letter[] own)
            {
                var (x,y,r,t) = control.Box;
                double side = Math.Min(r-x,t-y);
                // A box that the page draws around the one of the form, and a sign that shows one.
                var marks = new List<ContentTrace.PathMark>(control.Marks.OfType<ContentTrace.PathMark>());
                foreach (var run in trace.Runs)
                    foreach (var mark in run.Marks)
                        if (mark is ContentTrace.PathMark { Unpainted:false } path && !owners.ContainsKey(path) && ContentTrace.Mapped(path.Ctm,path.Box) is var (left,top,right,bottom) && left > x-3 && top > y-3 && right < r+3 && bottom < t+3 &&
                            Math.Max(right-left,bottom-top) > .5*side) marks.Add(path);
                var signs = page.Where(l => l.X+l.Advance/2 > x && l.X+l.Advance/2 < r && l.Y > y+.3*(t-y) && l.Y-.4*l.Size < t && l.Advance > .5*side).ToArray();
                taken.UnionWith(signs);
                var near = Beside(control.Box,4*side+12);
                double level = near?.Y ?? t-.12*(t-y), size = near?.Size ?? .8*side, sign = Math.Min(1.2*side,near != null ? 1.2*size : 72);
                // The letter is as wide as it is high, and a space has to fit before the text behind it.
                if (near != null && near.X > x) sign = Math.Min(sign,Math.Max(near.X-x-.3*size,.8*size));
                return new([.. own,.. signs],marks,(x,level-.9*size,x+sign,level+.2*size),level,size) { Field = new(control.Control,"",0,false,sign) };
            }

            PageReading.Inset Written(FlowControl control,Letter[] own,Letter[] seen)
            {
                var (x,_,r,t) = control.Box;
                double size = seen.GroupBy(l => l.Size).MaxBy(g => g.Count())!.Key, level = seen.Min(l => l.Y);
                if (Beside((x,level-size,r,level),200) is { } near && Math.Abs(near.Y-level) < .4*size) level = near.Y;
                // Underscores are the line on which somebody is to write.
                var line = new List<Letter>();
                Letter[] scores = [.. page.Where(l => l.Text == "_" && !taken.Contains(l) && Math.Abs(l.Y-level) < .5*size && l.X+l.Advance/2 is var middle &&
                    !controls.Any(c => c != control && c.Box is var (left,top,right,bottom) && middle > left && middle < right && l.Y > top && l.Y < bottom+.5*size)).OrderBy(l => l.X)];
                for (int i = 0,next; i < scores.Length; i = next)
                {
                    for (next = i+1; next < scores.Length && scores[next].X-scores[next-1].X-scores[next-1].Advance < .1*size;) next++;
                    if (scores[i].X < r && scores[next-1].X+scores[next-1].Advance > x) line.AddRange(scores[i..next]);
                }
                taken.UnionWith(line);
                bool lined = line.Count > 2;
                var marks = new List<ContentTrace.PathMark>();
                if (control.Empty)
                {
                    double blank = (seen[0].Style.Font?.Name ?? "") switch { var n when n.Contains("Courier") => .6, var n when n.Contains("Times") => .25, _ => .278 }*size, from = lined ? line.Min(l => l.X) : x+2, to = lined ? line.Max(l => l.X+l.Advance) : r-2;
                    int blanks = Math.Clamp((int)((to-from)/blank),1,200);
                    return new([.. own,.. line],marks,(from,level-.9*size,lined ? to : from+blanks*blank,level+.2*size),level,size) { Field = new(control.Control,"",blanks,lined,0) };
                }
                double left = seen.Min(l => l.X), right = seen.Max(l => l.X+l.Advance), last = seen.Max(l => l.Y);
                if (control.Control is PdfListBox)
                    // The color behind what is chosen.
                    foreach (var path in control.Marks.OfType<ContentTrace.PathMark>())
                        if (path is { Fill:true, Stroke:false } && ContentTrace.Mapped(path.Ctm,path.Box) is var box && box.T-box.Y < 1.8*size) marks.Add(path);
                // Each letter stands in the middle of a part of the box.
                double apart = control.Control is PdfTextField { Comb:true, MaxLength: >1 and var most } && seen.Length > 1 ? (r-x)/most-seen.Average(l => l.Advance) : 0;
                return new([.. own,.. line],marks,(left,level-.9*size,right,last+.2*size),level,size) { Field = new(control.Control,Said(control.Control,Drawn(seen,size)),0,lined,0) { Apart = apart > 0 ? Math.Round(apart*20)/20 : 0 } };
            }
        }

        // What the letters say, line by line.
        static string Drawn(Letter[] letters,double size)
        {
            var said = new StringBuilder();
            Letter? before = null;
            foreach (var letter in letters.OrderBy(l => Math.Round(l.Y/(.6*size))).ThenBy(l => l.X))
            {
                if (before != null)
                    if (Math.Abs(letter.Y-before.Y) > .6*size) said.Append('\n');
                    else if (letter.X-before.X-before.Advance > .18*size) said.Append(' ');
                said.Append(letter.Text);
                before = letter;
            }
            return said.ToString();
        }

        // The value, if this is what it shows. Scripts can write it in another way, for example as an amount.
        static string Said(PdfFormControl control,string shown)
        {
            switch (control)
            {
                case PdfTextField text: return Same(text.Value,shown) ? text.Value.TrimEnd('\n') : shown.Replace('\n',text.Multiline ? '\n' : ' ');
                case PdfComboBox combo: return combo.Choices.FirstOrDefault(c => (c.Export ?? c.Label) == combo.Value)?.Label is { } label && Same(label,shown) ? label : shown.Replace('\n',' ');
                case PdfListBox list: return string.Join("; ",list.Choices.Where(c => list.Values.Contains(c.Export ?? c.Label)).Select(c => c.Label));
                default: return shown;
            }

            static bool Same(string value,string shown)
            {
                char[] a = [.. value.Where(c => !char.IsWhiteSpace(c)).Order()], b = [.. shown.Where(c => !char.IsWhiteSpace(c)).Order()];
                return a.AsSpan().SequenceEqual(b);
            }
        }
    }

    sealed partial class Interpreter
    {
        /// <summary>Traces a letter at a place of the page as it is shown.</summary>
        internal void TraceLetter(Dict font,double size,double x,double y,uint color)
        {
            string Said(double value) => value.ToString("0.###",CultureInfo.InvariantCulture);
            var program = $"BT {Said((color >> 16 & 255)/255.0)} {Said((color >> 8 & 255)/255.0)} {Said((color & 255)/255.0)} rg /F {Said(size)} Tf {Said(x)} {Said(page.Height-y)} Td (x) Tj ET";
            Execute(Encoding.ASCII.GetBytes(program),new State(new Matrix(1,0,0,-1,0,page.Height),[]) { ClipBox = (-1e6,-1e6,1e6,1e6) },new Dict { ["Font"] = new Dict { ["F"] = font } });
        }
    }
}
