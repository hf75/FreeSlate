using System.Collections.Concurrent;
using System.Reflection;
using System.Text;

namespace FreeSlate.Ocr;

/// <summary>Reads the text in pictures of pages, for <see cref="PdfEditSession.RecognizeText"/>. It works on this computer alone, with
/// networks that the PaddleOCR project has trained, and needs no other library. One of them can work for several threads at the same time.
/// <para>The networks that come with it read languages with Latin letters. Others of PaddleOCR can be opened in the ONNX format.</para></summary>
public sealed class TextRecognizer : IPdfTextRecognizer
{
    // The size in which text of a page is found best, in pixels per inch, and how many pixels the picture gets at most.
    const double Seen = 140, Largest = 40e6;
    // How many lines tell whether a page stands on its head.
    const int Tried = 6;

    readonly TextFinder finder;
    readonly LineReader reader;
    readonly Alphabet alphabet;

    /// <summary>Lines that are less sure than this are left out: most of them are none.</summary>
    public double LeastConfidence { get; init; } = .5;

    /// <summary>For text with Latin letters.</summary>
    public TextRecognizer() : this(Model("latin.onnx"),Letters(Model("latin.txt"))) { }

    /// <summary>With another network of PaddleOCR, for other letters.</summary>
    /// <param name="reading">An ONNX file that reads lines of text.</param>
    /// <param name="letters">What it can say, in its own order, without the space at the end.</param>
    /// <param name="finding">An ONNX file that finds lines of text. The one that is there already finds those of all languages.</param>
    public TextRecognizer(byte[] reading,IReadOnlyList<string> letters,byte[]? finding = null)
    {
        ArgumentNullException.ThrowIfNull(reading);
        ArgumentNullException.ThrowIfNull(letters);
        alphabet = new([.. letters]);
        (finder,reader) = (new(new(finding ?? Model("finding.onnx"))),new(new(reading),alphabet));
    }

    /// <summary>With other networks as PaddleOCR publishes them: folders with the files inference.onnx and inference.yml.</summary>
    /// <param name="reading">The folder of a network for text recognition. Its second file tells its letters.</param>
    /// <param name="finding">The folder of one for text detection.</param>
    public static TextRecognizer Open(string reading,string? finding = null) => new(File.ReadAllBytes(Path.Combine(reading,"inference.onnx")),
        Listed(File.ReadAllLines(Path.Combine(reading,"inference.yml"))),finding == null ? null : File.ReadAllBytes(Path.Combine(finding,"inference.onnx")));

    static byte[] Model(string name)
    {
        using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(name) ?? throw new FileNotFoundException("The library has been built without its networks.",name);
        var data = new byte[stream.Length];
        stream.ReadExactly(data);
        return data;
    }

    static string[] Letters(byte[] text) => Encoding.UTF8.GetString(text).ReplaceLineEndings("\n").Split('\n');

    // The entries of a list in a YAML file, some of them in quotation marks.
    internal static string[] Listed(IEnumerable<string> lines)
    {
        var letters = lines.SkipWhile(l => l.Trim() != "character_dict:").Skip(1).Select(l => l.TrimStart(' ')).TakeWhile(l => l.StartsWith("- ",StringComparison.Ordinal)).Select(l => Plain(l[2..].Trim(' ','\r'))).ToArray();
        return letters.Length == 0 ? throw new InvalidDataException("The file does not tell the letters of the network.") : letters;

        static string Plain(string text)
        {
            if (text is ['\'',..,'\''] and not "'") return text[1..^1].Replace("''","'");
            if (text is not ['"',..,'"'] or "\"") return text;
            string inner = text[1..^1];
            if (inner is ['\\','x' or 'u' or 'U',..]) return char.ConvertFromUtf32(Convert.ToInt32(inner[2..],16));
            return inner is ['\\',var one] ? one switch { 't' => "\t", '_' => "\u00a0", _ => one.ToString() } : inner;
        }
    }

    /// <inheritdoc/>
    public IReadOnlyList<PdfRecognizedLine> Recognize(PdfScan scan,CancellationToken token = default)
    {
        ArgumentNullException.ThrowIfNull(scan);
        if (scan.Width <= 0 || scan.Height <= 0 || scan.Pixels.LongLength < 3L*scan.Width*scan.Height) throw new ArgumentException("Expected three bytes for each pixel of the picture.",nameof(scan));
        var picture = new Picture(scan.Width,scan.Height,scan.Pixels);
        double scale = Math.Min(Math.Clamp(scan.Resolution > 0 ? Seen/scan.Resolution : 1,.05,2),Math.Sqrt(Largest/scan.Width/scan.Height));
        var strips = finder.Find(picture,scale,true,token);
        if (strips.Count == 0) return [];
        var main = TextFinder.Main(strips);
        var weights = alphabet.Weights(scan.Languages);
        // Text in the same direction stands on its head or not as a whole.
        var lines = new List<ReadLine>();
        foreach (var group in strips.GroupBy(s => (int)Math.Round(Math.Abs(Math.Atan2(s.Down*main.Right-s.Right*main.Down,s.Right*main.Right+s.Down*main.Down))/(Math.PI/4))%4))
        {
            var several = group.OrderByDescending(s => s.Long/s.High).ToArray();
            // All of them look the same way, also those that have been measured the other way round.
            var first = several[0];
            several = [.. several.Select(s => s.Right*first.Right+s.Down*first.Down < 0 ? s.Turned() : s)];
            var trial = several.Where(s => s.Long >= 2*s.High).OrderBy(s => Math.Abs(s.Long/s.High-12)).Take(Tried).ToArray();
            bool turned = false;
            if (trial.Length != 0)
            {
                var both = Read(picture,[.. trial,.. trial.Select(s => s.Turned())],weights,token);
                turned = Worth(both.Skip(trial.Length)) > Worth(both.Take(trial.Length));
            }
            var read = Read(picture,[.. several.Select(s => turned ? s.Turned() : s)],weights,token);
            // Letters are hard to read if there is much room around them, and a single line can still stand the other way.
            Again(l => l.Sure < .97,s => s with { High = .85*s.High },0);
            Again(l => l.Sure < .75 && l.Strip.Long >= 2*l.Strip.High,s => s.Turned(),.15);
            // Nothing but a dash or a dot is mostly none.
            lines.AddRange(read.Where(l => l.Sure >= LeastConfidence && (l.Text.Length > 2 || l.Text.Any(c => char.IsLetterOrDigit(c) || char.IsSymbol(c) && c != '−'))));

            void Again(Func<ReadLine,bool> doubtful,Func<Strip,Strip> other,double better)
            {
                int[] which = [.. Enumerable.Range(0,read.Length).Where(i => doubtful(read[i]))];
                var second = Read(picture,[.. which.Select(i => other(read[i].Strip))],weights,token);
                for (int i = 0; i < which.Length; i++)
                    if (second[i].Sure > read[which[i]].Sure+better) read[which[i]] = second[i];
            }
        }
        if (lines.Count == 0) return [];
        var (right,down) = TextFinder.Main([.. lines.Select(l => l.Strip)]);
        // The direction in which most of the letters are read.
        if (lines.Sum(l => l.Text.Length*Math.Sign(l.Strip.Right*right+l.Strip.Down*down)) < 0) (right,down) = (-right,-down);
        var boxes = lines.Select((l,i) =>
        {
            var strip = l.Strip;
            var box = TextFinder.Within([strip.At(0,0),strip.At(strip.Long,0),strip.At(0,strip.High),strip.At(strip.Long,strip.High)],right,down);
            double along = box.X*right+box.Y*down, across = box.Y*right-box.X*down;
            return new ReadingOrder.Box(i,along-box.Long/2,across-box.High/2,along+box.Long/2,across+box.High/2);
        }).ToArray();
        var sizes = Sizes(lines);
        return [.. ReadingOrder.Of(boxes).Select(i => Line(lines[i],sizes[i]))];
    }

    // How far the letters of a text reach above and below the line they stand on, in relation to their size.
    static (double Above,double Below) Reach(string text)
    {
        const string deep = "gjpqyçşţģķļņŗ()[]{}|§@$/\\", tall = "bdfhklijtß()[]{}|/\\!?\"'%&$§€@#";
        double above = .5, below = 0;
        foreach (char c in text)
        {
            above = Math.Max(above,char.IsUpper(c) ? c > 127 ? .88 : .72 : char.IsDigit(c) || c > 127 && char.IsLetter(c) || tall.Contains(c) ? .72 : 0);
            below = Math.Max(below,deep.Contains(c) ? .21 : c is ',' or ';' or 'Q' ? .13 : 0);
        }
        return (above,below);
    }

    // The size of the letters follows from their ink and from which letters they are. Lines that hardly differ have the same one.
    static double[] Sizes(List<ReadLine> lines)
    {
        var own = lines.Select(l => Reach(l.Text) is var (above,below) && (l.Below-l.Above)/(above+below) is var size && size >= .5*l.Strip.High && size <= 1.15*l.Strip.High ? size : 0).ToArray();
        return [.. own.Select((size,i) =>
        {
            if (size == 0) return .8*lines[i].Strip.High;
            var near = own.Select((s,k) => (Size:s,Count:lines[k].Text.Length)).Where(s => s.Size > size*.87 && s.Size < size*1.15).OrderBy(s => s.Size).ToArray();
            double half = near.Sum(s => s.Count)/2.0;
            return near.First(s => (half -= s.Count) <= 0).Size;
        })];
    }

    static double Worth(IEnumerable<ReadLine> lines) => lines.Sum(l => l.Sure*l.Text.Length)/Math.Max(1,lines.Sum(l => l.Text.Length))*Math.Min(1,lines.Sum(l => l.Text.Length)/8.0);

    ReadLine[] Read(Picture picture,Strip[] strips,float[] weights,CancellationToken token)
    {
        var result = new ReadLine[strips.Length];
        // The long ones first, so that nobody waits for one of them at the end.
        var order = Enumerable.Range(0,strips.Length).OrderByDescending(i => strips[i].Long/strips[i].High).ToArray();
        Parallel.ForEach(Partitioner.Create(order,EnumerablePartitionerOptions.NoBuffering),new() { CancellationToken = token },i => result[i] = reader.Read(picture,strips[i],weights,token));
        return result;
    }

    static PdfRecognizedLine Line(ReadLine line,double size)
    {
        const double high = .76, deep = .19;
        var strip = line.Strip;
        var (above,below) = Reach(line.Text);
        // The line the letters stand on, as their upper and their lower end tell it, and then more exactly.
        var (stand,slope) = line.Stand(Math.Abs(line.Below-line.Above-(above+below)*size) < .25*size ? (line.Above+above*size+line.Below-below*size)/2 : line.Below-below*size,size);
        return new([.. line.Words.Select(w =>
        {
            return new PdfRecognizedWord(w.Text,new(At(w.From,-high*size),At(w.To,-high*size),At(w.From,deep*size),At(w.To,deep*size))) { Confidence = w.Sure };

            PdfPoint At(double along,double below) => strip.At(along-slope*below,stand+slope*along+below) is var (x,y) ? new(x,y) : default;
        })]);
    }
}
