using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace XlsxCheck.Checks;

/// <summary>
/// Equations as Word 365 and PowerPoint 365 set them (read from their own PDF files): the places of the letters of several hundred typed
/// equations, how equations of slides are broken into lines and how high these are, and where the baselines of a slide's text lie at many line
/// spacings. PowerPoint's PDF has the signs of a slide's equation where the fonts' own widths put them, its picture and ours on whole pixels: as
/// far as a pixel, three quarters of a point, beside (and what is wanted is written in tenths).
/// </summary>
public sealed class EquationSteps : SmallSteps
{
    public override string Name => "equations";

    const string M = "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"";

    public override void Run(string folder)
    {
        var typed = Typed.Split('\n', StringSplitOptions.RemoveEmptyEntries).Select(line => line.TrimEnd('\r')).Select(line => line.Split(" = ", 2) is [var text, var places]
            ? (Text: text, Word: places.Split(" | ")[0], Slide: places.Split(" | ")[^1]) : default).ToList();
        var word = Rows(DocxConverter.ToScenes(Saved(folder, "typed.docx", WordShapeSteps.Document(string.Concat(typed.Select(line => $"<w:p><m:oMathPara {M}>{Set(line.Text, "<w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/><w:sz w:val=\"40\"/></w:rPr>")}</m:oMathPara></w:p>"))))));
        var slide = typed.Chunk(20).SelectMany(some => Rows(Slides(folder, string.Concat(some.Select(line => Paragraph("", line.Text, "", "left", 20)))))).ToList();
        for (var i = 0; i < typed.Count; i++)
        {
            Near($"Word: {typed[i].Text}", typed[i].Word, word.ElementAtOrDefault(i));
            Near($"PowerPoint: {typed[i].Text}", typed[i].Slide, slide.ElementAtOrDefault(i), Pixel + 0.05);
        }
        foreach (var line in Broken.Split('\n', StringSplitOptions.RemoveEmptyEntries).Select(line => line.TrimEnd('\r')))
        {
            var (asked, wanted) = (line[..line.LastIndexOf(" = ", StringComparison.Ordinal)], line[(line.LastIndexOf(" = ", StringComparison.Ordinal) + 3)..]);
            var (width, kind) = (double.Parse(asked.Split(' ')[0], CultureInfo.InvariantCulture), asked.Split(' ')[1]);
            var text = asked[(asked.IndexOf(kind, StringComparison.Ordinal) + 2)..].Split(['[', ']']);
            var rows = Rows(Slides(folder, Paragraph(text[0], text[1], text[2], kind switch { "l" => "left", "r" => "right", "c" => "center", "g" => "centerGroup", _ => null }, 18), width));
            var lines = wanted.Split(" / ").Select(l => l.Split(' ', 3)).ToList();
            // A baseline lies on a whole pixel.
            var same = rows.Count == lines.Count && rows.Zip(lines).All(l => l.First.Text == l.Second[2] && Math.Abs(l.First.Places[0] - Number(l.Second[0])) < 0.5 && Math.Abs(l.First.Y - Number(l.Second[1])) < Pixel);
            Is(asked, "", same ? "" : string.Join(" / ", rows.Select(l => string.Create(CultureInfo.InvariantCulture, $"{l.Places[0]:0.#} {l.Y:0.#} {l.Text}"))));
        }
        foreach (var line in Beside.Split('\n', StringSplitOptions.RemoveEmptyEntries).Select(line => line.TrimEnd('\r')))
        {
            var (asked, wanted) = line.Split(" = ") is [var left, var right] ? (left.Split(' ', 3), right.Split(' ').Select(Number).ToArray()) : default;
            var pages = Slides(folder, Mixed(int.Parse(asked[0], CultureInfo.InvariantCulture), int.Parse(asked[1], CultureInfo.InvariantCulture), asked[2]), 300);
            var rows = OdfPlaceSteps.Pieces(pages, 72.0 / 96).SelectMany(t => t.Text.Select((c, i) => (Letter: c, Y: t.At(i).Y - 20))).Where(l => l.Letter is 'H' or 'M')
                .Select(l => Math.Round(l.Y, 2)).Order().Aggregate(new List<double>(), (all, y) => all.Count > 0 && y - all[^1] < 1 ? all : [.. all, y]);
            // A twentieth of the equation's size: a raised fraction reaches 0.9 pt higher in PowerPoint at 28 pt.
            Is(string.Join(' ', asked), "", rows.Count == wanted.Length && rows.Zip(wanted).All(y => Math.Abs(y.First - y.Second) < Number(asked[1]) / 20) ? "" : string.Join(' ', rows.Select(y => y.ToString("0.#", CultureInfo.InvariantCulture))));
        }
        // The row of pixels the baseline of a line of Courier New, 18 pt, lies on at so many hundredths of single spacing (PowerPoint's picture).
        foreach (var (percent, baseline) in new[] { (70, 15), (90, 19), (100, 21), (105, 23), (110, 23), (120, 25), (135, 29), (150, 32), (170, 36) })
        {
            var rows = Rows(Slides(folder, $"<a:p><a:pPr><a:lnSpc><a:spcPct val=\"{percent}000\"/></a:lnSpc></a:pPr><a:r><a:rPr lang=\"en-US\" sz=\"1800\"><a:latin typeface=\"Courier New\"/></a:rPr><a:t>a</a:t></a:r></a:p>"));
            Is($"Courier New at {percent} %", baseline, rows is [var row] ? (int)Math.Floor(row.Y / Pixel + 0.01) : -1);
        }
    }

    static double Number(string text) => double.Parse(text, CultureInfo.InvariantCulture);

    /// <summary>A pixel of a slide in points.</summary>
    const double Pixel = 0.75;

    void Near(string what, string wanted, (double Y, string Text, double[] Places) row, double tolerance = 0.45)
    {
        var (places, got) = (wanted.Split(' ').Select(Number).ToArray(), (row.Places ?? []).Select(x => x - row.Places![0]).ToArray());
        Is(what, "", places.Length == got.Length && places.Zip(got).All(p => Math.Abs(p.First - p.Second) < tolerance) ? "" : string.Join(' ', got.Select(x => x.ToString("0.#", CultureInfo.InvariantCulture))));
    }

    static string Saved(string folder, string name, byte[] file)
    {
        var path = Path.Combine(folder, name);
        File.WriteAllBytes(path, file);
        return path;
    }

    static string Set(string text, string look) => $"<m:oMath><m:r>{look}<m:t xml:space=\"preserve\">{text.Replace("&", "&amp;").Replace("<", "&lt;")}</m:t></m:r></m:oMath>";

    /// <summary>A paragraph with an equation: among text, or by itself with its alignment.</summary>
    static string Paragraph(string before, string text, string after, string? align, int size)
    {
        var equation = Set(text, $"<a:rPr lang=\"en-US\" sz=\"{size}00\" i=\"1\"><a:latin typeface=\"Cambria Math\"/></a:rPr>");
        if (align != null)
            equation = $"<m:oMathPara><m:oMathParaPr><m:jc m:val=\"{align}\"/></m:oMathParaPr>{equation}</m:oMathPara>";
        string Run(string run) => run.Length == 0 ? "" : $"<a:r><a:rPr lang=\"en-US\" sz=\"{size}00\"><a:latin typeface=\"Calibri\"/></a:rPr><a:t>{run}</a:t></a:r>";
        return $"<a:p>{Run(before)}<a14:m xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" {M}>{equation}</a14:m>{Run(after)}<a:endParaRPr lang=\"en-US\" sz=\"{size}00\"><a:latin typeface=\"Calibri\"/></a:endParaRPr></a:p>";
    }

    /// <summary>A paragraph of the letter H with equations between, as <see cref="Beside"/> writes them, and one of an M of 12 pt after it.</summary>
    static string Mixed(int text, int size, string what)
    {
        var look = $"<a:rPr lang=\"en-US\" sz=\"{size}00\" i=\"1\"><a:latin typeface=\"Cambria Math\"/></a:rPr>";
        string Of(string letter) => $"<m:r>{look}<m:t>{letter}</m:t></m:r>";
        var control = $"<m:ctrlPr>{look}</m:ctrlPr>";
        var fraction = $"<m:f><m:fPr>{control}</m:fPr><m:num>{Of("a")}</m:num><m:den>{Of("b")}</m:den></m:f>";
        string Piece(string piece) => piece switch
        {
            "f" => fraction,
            "u" => $"<m:sSup><m:sSupPr>{control}</m:sSupPr><m:e>{Of("x")}</m:e><m:sup>{fraction}</m:sup></m:sSup>",
            "d" => $"<m:sSub><m:sSubPr>{control}</m:sSubPr><m:e>{Of("x")}</m:e><m:sub>{fraction}</m:sub></m:sSub>",
            _ => Of(piece),
        };
        string Run(string run, int of) => $"<a:r><a:rPr lang=\"en-US\" sz=\"{of}00\"><a:latin typeface=\"Calibri\"/></a:rPr><a:t>{run}</a:t></a:r>";
        var equations = what.Split(" H ").Select(e => $"<a14:m xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" {M}><m:oMath>{string.Join(Of("+"), e.Split('+').Select(Piece))}</m:oMath></a14:m>");
        return $"<a:p>{Run("H ", text)}{string.Join(Run(" H ", text), equations)}{Run(" H", text)}</a:p><a:p>{Run("M", 12)}</a:p>";
    }

    static List<PageScene> Slides(string folder, string paragraphs, double width = 260) =>
        PptxConverter.ToScenes(Saved(folder, "typed.pptx", VariableFontSteps.Slide(paragraphs, width: width)));

    static IEnumerable<T> All<T>(IEnumerable<SceneItem> items) where T : SceneItem => items.SelectMany(i => i is IHoldsItems holder ? All<T>(holder.Items) : i is T one ? [one] : []);

    /// <summary>The lines of letters on pages, from the top of the text and its left edge, where the equations of slides begin to count.</summary>
    static List<(double Y, string Text, double[] Places)> Rows(List<PageScene> pages)
    {
        var rows = new List<(double Y, string Text, double[] Places)>();
        foreach (var page in pages)
        {
            var letters = OdfPlaceSteps.Pieces([page], 72.0 / 96).SelectMany(t => t.Text.Select((c, i) => (Letter: c.ToString(), X: t.At(i).X - 20, Y: t.At(i).Y - 20)))
                .Concat(All<MathGlyphItem>(page.Items).Select(g => (Letter: (g.Character ?? g.Text ?? "?").Normalize(NormalizationForm.FormKC), g.X, g.Y)))
                .Where(l => l.Letter.Trim().Length > 0).OrderBy(l => l.Y).ToList();
            while (letters.Count > 0)
            {
                var line = letters.TakeWhile(l => l.Y < letters[0].Y + 2).OrderBy(l => l.X).ToList();
                letters.RemoveRange(0, line.Count);
                rows.Add((line[^1].Y, string.Concat(line.Select(l => l.Letter)), [.. line.Select(l => l.X)]));
            }
        }
        return rows;
    }

    /// <summary>Equations of 20 pt: the places of their letters in Word, and behind a line those on slides where they are others.</summary>
    const string Typed = """
        3.14 = 0 11 15.1 26.2
        3,14 = 0 11 15.1 26.2
        x.5 = 0 11.3 18.7
        1,000,000 = 0 11 15.1 26.2 37.2 48.4 52.6 63.6 74.6 | 0 11.2 15.3 26.3 37.4 48.6 52.8 63.9 74.9
        a.b = 0 11.6 19.1
        f. = 0 11.6
        1:2 = 0 11 19.7
        3.x = 0 11 18.5
        x. = 0 11.3
        x. y = 0 11.3 18.7
        0.5x = 0 11 15.1 26.2
        a,b = 0 11.6 19.1
        a, b = 0 11.6 19.1
        1.2.3 = 0 11 15.1 26.3 30.4
        f(x). = 0 11.6 19.9 31.1 39.5
        a?b = 0 11.6 23.4
        a? = 0 11.6
        n! = 0 11.8
        n!b = 0 11.8 20.9
        x∈A⊄B = 0 16.8 34.8 53.3 73.7
        A⇌B = 0 18.4 40.7
        x⟶y = 0 16.8 46
        ∴x=y = 0 17 33.8 54.4
        x≲y = 0 16.8 37.3
        a/b = 0 11.6 21.5
        a|b = 0 11.6 18
        |x| = 0 6.4 17.5
        |x|=3 = 0 6.4 17.5 29.5 49.9
        ‖x‖ = 0 10.6 21.8
        ∀x∃y = 0 12.6 23.8 35.5
        ¬p = 0 15
        x∫f = 0 11.3 27.1
        ∫f = 0 15.8
        ∫_ = 0 15.8
        a–b = 0 16.1 35.5 | 0 11.7 25
        a—b = 0 16.1 35.5 | 0 11.7 34.9
        a‑b = 0 16.1 35.5 | 0 11.2 17.8
        x*y = 0 15.7 29.8
        x⋆y = 0 15.7 30.5
        ⅆx = 0 12.2
        ∫fⅆx = 0 15.8 30.7 43
        aⅆx = 0 15 27.2
        xⅇ = 0 11.3
        √x = 0 13.2
        a√x = 0 11.6 24.8
        x→∞ = 0 16.8 39.1
        x…y = 0 14.6 33
        x,…,y = 0 11.3 18.7 37.1 44.5
        x+…+y = 0 15.7 35 55.6 74.9
        x⋯y = 0 14.6 35
        x+⋯+y = 0 15.7 35 55.6 74.9
        x⋅y = 0 15.7 25.8
        x=−y = 0 16.8 37.3 52.3
        −x = 0 15
        +x = 0 15
        (−x) = 0 8.3 23.3 34.4
        [−x] = 0 7 22 33.2
        {a,b} = 0 7.8 19.3 26.8 38
        ⟨x⟩ = 0 7.2 18.5
        ⟨−x⟩ = 0 7.2 22.2 33.4
        ⌈−x⌉ = 0 7 22 33.2
        x≠−y = 0 16.8 37.3 52.3
        x:=y = 0 11.3 19.8 40.3
        f:A→B = 0 11.6 20.2 38.6 61
        x::y = 0 11.3 19.8 28.4
        a;b = 0 11.6 20.3
        x% = 0 10.7
        5% = 0 11
        5 % = 0 15.5
        x′ = 0 10.7
        x″+y = 0 10.7 23.6 43.1
        2⋅3 = 0 15.5 25.6
        2⋅3⋅4=24 = 0 15.5 25.6 41.2 51.2 67.8 88.3 99.4
        A∪B = 0 17.3 35.4
        A∖B = 0 17.3 32.9
        A\B = 0 12.8 22.7
        ∂f/∂x = 0 11.2 22.7 32.5 43.7
        Δx = 0 12.2
        ∆x = 0 11.9
        ∇f = 0 12.2
        ℝ = 0
        x∈ℝ = 0 16.8 34.8
        ℝ→ℝ = 0 20.4 42.7
        x̂ = 0 10.7
        a~b = 0 11.6 25.9
        ∼a = 0 19.8
        ≈3 = 0 20.3
        =3 = 0 20.5
        <3 = 0 20.5
        3< = 0 16.7
        3= = 0 16.7
        3+ = 0 15.5
        a∣b = 0 17.2 28.6
        P(A|B) = 0 12.8 21.2 34.1 40.4 54
        P(A∣B) = 0 12.8 21.2 39.6 51 64.7
        ∑x = 0 14.2
        a∑x = 0 11.6 25.8
        ∏x = 0 16.3
        ⋃A = 0 15.5
        a⋃A = 0 11.6 27.1
        x^2 = 0 11.3 22.3
        x_1 = 0 11.3 18.7
        x² = 0 10.7
        2x+3y = 0 11 26.8 46.2 57.2
        sin x = 0 9.3 15.6 31.8
        sin(x) = 0 9.3 15.6 27.4 35.6 46.9
        x° = 0 10.7
        5° = 0 11
        €5 = 0 12.6
        5€ = 0 11
        5 kg = 0 15.5 26.5
        m/s = 0 17.2 27
        α+β = 0 17 36.5
        Γ−Δ = 0 17.2 36.6
        a∧b = 0 16.1 32.3
        ¬a∨b = 0 15 31 47.3
        a⊕b = 0 16.1 40.4
        a† = 0 17.2
        a‡ = 0 17.2
        a†b = 0 17.2 33.1
        •a = 0 13.3
        a•b = 0 16.1 29.4
        x• = 0 15.7
        a≡b = 0 17.2 37.7
        a≅b = 0 17.2 37.7
        a⊥b = 0 17.2 36
        a∥b = 0 17.2 32
        ∠ABC = 0 13.2 25.9 39.1
        △ABC = 0 21.1 33.8 47
        ▵x = 0 21.1
        a□b = 0 11.2 24.4
        ■ = 0
        ∎ = 0
        ×b = 0 18.7 | 0 14.3
        ⋅b = 0 10.1
        ∗b = 0 14.2
        ∪B = 0 18.1
        ∧b = 0 16.2
        ±b = 0 15
        ∓b = 0 15
        ÷b = 0 19.4
        ∘b = 0 13.3
        ⊕b = 0 24.4
        (+b = 0 8.3 23.3
        (×b) = 0 8.3 27 38.3 | 0 8.3 22.6 33.7
        (3+) = 0 8.3 19.3 34.3
        (3×) = 0 8.3 23.8 38.2 | 0 8.3 19.3 33.6
        3× = 0 15.5 | 0 11.2
        3− = 0 15.5
        x− = 0 15.7
        x=+y = 0 16.8 37.3 52.3
        x=×y = 0 16.8 31.8 50.5 | 0 16.8 31.8 46.1
        x+×y = 0 15.7 30.7 49.3 | 0 15.7 30.7 45
        x+−y = 0 15.7 35 50
        x×−y = 0 15.7 34.4 49.4 | 0 11.3 25.6 40.6
        x×+y = 0 15.7 34.4 49.4 | 0 11.3 25.6 40.6
        a,−b = 0 11.6 19.1 34.1
        a,×b = 0 11.6 15.7 34.4 | 0 11.7 15.7 30
        a;+b = 0 11.6 20.3 35.3
        a++b = 0 16.1 35.5 50.5
        a−−b = 0 16.1 35.5 50.5
        a+=b = 0 11.6 26.6 47 | 0 16.1 31.1 51.6
        a×=b = 0 16.1 30.4 50.9 | 0 11.7 25.9 46.5
        a==b = 0 17.2 32.2 52.7
        a<=b = 0 17.2 32.2 52.7
        a=…=b = 0 17.2 37.7 60.4 80.9
        a<⋯<b = 0 17.2 37.7 60.4 81
        a=⋯ = 0 17.2 37.7
        …,n = 0 18.4 25.8
        1,…,n = 0 11 18.5 36.8 44.3
        i=1,…,n = 0 12.5 33 44 51.5 70 77.4
        …+b = 0 18.4 37.8
        ⋯+b = 0 20.5 39.8
        a+⋯ = 0 16.1 35.5
        (…) = 0 8.3 26.6
        (a,…) = 0 8.3 19.9 27.4 45.7
        a… = 0 15
        …a = 0 18.4
        a…. = 0 15 30.1 | 0 15 33.3
        x.y = 0 11.3 18.7
        x! = 0 11.3
        x!y = 0 11.3 20.3
        2!3 = 0 11 20.2
        x!. = 0 11.3 17
        a. = 0 11.6
        a. b = 0 11.6 19.1
        a.  b = 0 11.6 24.6 | 0 11.7 23.5
        a; b = 0 11.6 24.7
        a.+b = 0 11.6 19.1 34.1
        1.5 = 0 11 15.1
        1. = 0 11
        .5 = 0 7.4
        .5x = 0 7.4 18.5
        x=.5 = 0 16.8 37.3 41.4
        x.=y = 0 11.3 18.7 39.2
        ? = 0
        a??b = 0 11.6 23.4 35.2
        a!?b = 0 11.6 17.4 29.2
        3,a = 0 11 18.5
        a,3 = 0 11.6 19.1
        3,14,15 = 0 11 15.1 26.2 37.3 41.4 52.4 | 0 11.2 15.3 26.3 37.6 41.7 52.7
        3, 14 = 0 11 18.5 29.5
        (3,14) = 0 8.3 19.3 23.5 34.6 45.6
        f(1,2) = 0 11.6 19.9 31 35 46.1
        f(1, 2) = 0 11.6 19.9 31 38.4 49.4
        f(x,2) = 0 11.6 19.9 31.1 38.5 49.7
        12,5 m = 0 11 22.2 26.3 41.8
        x,1 = 0 11.3 18.7
        1,x = 0 11 18.5
        1;2 = 0 11 19.7
        1:2:3 = 0 11 19.7 30.7 39.4
        12:30 = 0 11 22.2 30.7 41.8
        a:b = 0 11.6 20.3
        x1,000 = 0 10.7 21.7 25.8 36.8 47.9
        10,000x = 0 11 22.2 26.3 37.3 48.4 59.4
        1.000,5 = 0 11 15.1 26.2 37.2 48.4 52.6
        ⅆ = 0
        2ⅆx = 0 14.4 26.6
        (ⅆx) = 0 8.3 20.5 31.8
        ⅆx/ⅆt = 0 12.2 23.5 37.7 49.9
        =ⅆx = 0 20.5 32.8
        ⅆxⅆy = 0 12.2 26.8 39
        ,ⅆx = 0 7.4 19.7
        ⅇⅆ = 0 13.7
        ⅅ = 0
        aⅅx = 0 15 29.5
        xⅈ = 0 11.3
        |a = 0 6.4
        a| = 0 11.6
        ||a|| = 0 6.4 12.7 24.2 30.6
        |−a| = 0 10.8 30.1 41.8
        |+a| = 0 10.8 30.1 41.8
        a|−b = 0 11.6 22.4 41.8
        a/−b = 0 11.6 21.5 36.5
        a/+b = 0 11.6 21.5 36.5
        /+ = 0 9.8
        √−x = 0 13.2 28.2
        √+x = 0 13.2 28.2
        ∑−x = 0 18.6 38
        ∫−x = 0 20.3 39.6
        ∀−x = 0 17 36.4
        ~−x = 0 18.7 38
        −−x = 0 19.4 38.8 | 0 19.5 34.5
        (−) = 0 8.3 23.3
        ^− = 0 15.5
        e^−x = 0 10.3 25.9 45.2
        ∞−x = 0 21.5 40.8
        ∞+ = 0 21.5
        ∂−x = 0 16.1 35.5
        %+ = 0 22.2
        5%+3 = 0 11 33.4 52.7
        5%x = 0 11 28.9
        5%− = 0 11 33.4
        x′+y = 0 10.7 20.3 39.6
        x′−y = 0 10.7 20.3 39.6
        x′y = 0 10.7 15.8
        °C = 0 7.6
        5°C = 0 11 18.6
        a·−b = 0 16.1 26.2 41.2
        − = 0
        + = 0
        × = 0
        = = 0
        (=) = 0 8.3 23.3
        a(− = 0 11.6 19.9
        a)+b = 0 11.6 24.4 43.8
        a)−b = 0 11.6 24.4 43.8
        )−b = 0 12.7 32.2
        [+ = 0 7
        a]−b = 0 11.6 23 42.5
        }−b = 0 12.2 31.6
        ⟩−b = 0 11.6 31
        a⟩b = 0 11.6 18.8
        ⟨a = 0 7.2
        (a)(b) = 0 8.3 19.9 28.2 36.5 47.8
        (a)b = 0 8.3 19.9 28.2
        b(a) = 0 11.3 19.6 31.2
        a)b = 0 11.6 19.9
        (a)= = 0 8.3 19.9 33.8
        =(a) = 0 20.5 28.8 40.4
        +(a) = 0 15 23.3 34.9
        (a)× = 0 8.3 19.9 32.6 | 0 8.3 19.9 28.2
        −(a) = 0 15 23.3 34.9
        (a)− = 0 8.3 19.9 32.6
        a..b = 0 11.6 19.1 26.5
        a...b = 0 11.6 19.1 26.5 34
        a?.b = 0 11.6 23.4 30.8
        a.?b = 0 11.6 19.1 30.8
        a.,b = 0 11.6 19.1 26.5
        a,.b = 0 11.6 19.1 26.5
        a.) = 0 11.6 19.1
        (a.) = 0 8.3 19.9 27.4
        a…) = 0 15 33.4
        a⋯) = 0 15 35.4
        (a⋯) = 0 8.3 23.3 43.7
        (⋯) = 0 8.3 28.8
        …(a) = 0 18.4 26.6 38.3
        ⋯(a) = 0 20.5 28.8 40.4
        (a)… = 0 8.3 19.9 31.6
        (a)⋯ = 0 8.3 19.9 31.6
        …… = 0 18.4
        ⋯⋯ = 0 20.5
        …⋯ = 0 18.4
        a…;b = 0 15 33.4 42
        a…:b = 0 15 33.4 42
        a…! = 0 15 33.4
        !… = 0 9
        a…? = 0 15 33.4
        /… = 0 13.1
        a/… = 0 11.6 24.7
        a/⋯ = 0 11.6 24.7
        /ⅆ = 0 14.3
        a/ⅆ = 0 11.6 25.9
        a/ⅅ = 0 11.6 25.9
        |ⅆx = 0 9.7 22
        √ⅆx = 0 13.2 25.4
        \ⅆx = 0 14.3 26.5 | 0 13.1 25.3
        ∑ⅆx = 0 17.5 29.8
        ∂ⅆx = 0 15 27.2
        ∞ⅆx = 0 20.4 32.6
        ⅆ+x = 0 16.7 36
        ⅆ=x = 0 17.8 38.3
        ⅆ(x) = 0 12.2 20.5 31.8
        (x)ⅆx = 0 8.3 19.6 31.2 43.4
        x!ⅆx = 0 11.3 20.3 32.5
        …ⅆx = 0 18.4 30.6
        ⅆ… = 0 15.6
        ⅆⅆ = 0 15.6
        ⅆ2 = 0 12.2
        ⅆ,x = 0 12.2 19.7
        ⅆ.x = 0 12.2 19.7
        +ⅆx = 0 18.2 30.5
        ×ⅆx = 0 18.7 31
        a×ⅆx = 0 16.1 34.8 47 | 0 11.7 30.4 42.6
        a+ⅆx = 0 16.1 35.5 47.8
        ⅆ×x = 0 16.7 35.4 | 0 12.3 26.5
        ⅆ∑x = 0 12.2 26.4
        ⅆ∫x = 0 12.2 28.1
        a∖−b = 0 16.1 31.6 46.6
        a\−b = 0 11.6 21.5 36.5 | 0 11.2 25.3 44.8
        a∣−b = 0 17.2 28.6 43.6
        a∥−b = 0 17.2 32 47
        a⋅−b = 0 16.1 26.2 41.2
        a×−b = 0 16.1 34.8 49.8 | 0 11.7 25.9 40.9
        a÷−b = 0 16.1 35.5 50.5
        a∪−b = 0 16.1 34.2 49.2
        a∘−b = 0 16.1 29.4 44.4
        a±−b = 0 16.1 35.5 50.5
        a−±b = 0 16.1 35.5 50.5
        a∓+b = 0 16.1 35.5 50.5
        ±×b = 0 19.4 38.2 | 0 15 29.3
        a−×b = 0 16.1 31.1 49.8 | 0 16.1 31.1 45.4
        a×+=b = 0 16.1 34.8 49.8 70.2 | 0 11.7 25.9 40.9 61.5
        a−=b = 0 11.6 26.6 47 | 0 16.1 31.1 51.6
        a±=b = 0 11.6 26.6 47 | 0 16.1 31.1 51.6
        a+≤b = 0 11.6 26.6 47.2 | 0 16.1 31.1 51.6
        a+→b = 0 11.6 26.6 48.8 | 0 16.1 31.1 53.4
        a+) = 0 11.6 26.6
        (a−) = 0 8.3 19.9 34.9
        (a±) = 0 8.3 19.9 34.9
        (a∪) = 0 8.3 24.4 38
        (a∘) = 0 8.3 24.4 33.2
        (a⋅) = 0 8.3 24.4 30
        [a+] = 0 7 18.6 33.6
        {a−} = 0 7.8 19.3 34.3
        a+,b = 0 11.6 26.6 34
        a−,b = 0 11.6 26.6 34
        a×,b = 0 16.1 30.4 37.8 | 0 11.7 25.9 33.4
        a+;b = 0 11.6 26.6 35.2
        a+.b = 0 11.6 26.6 34
        a×.b = 0 16.1 30.4 37.8 | 0 11.7 25.9 33.4
        a+:b = 0 11.6 26.6 35.2
        a+! = 0 16.1 35.5
        a×! = 0 16.1 34.8 | 0 11.7 25.9
        a+… = 0 16.1 35.5
        a×… = 0 16.1 34.8 | 0 11.7 29.2
        a+(b) = 0 16.1 35.5 43.8 55
        a×(b) = 0 16.1 34.8 43.1 54.4 | 0 11.7 25.9 34.2 45.4
        (a)+(b) = 0 8.3 19.9 32.6 52.1 60.4 71.6
        +(−a) = 0 15 23.3 38.3 49.8
        √+ = 0 13.2
        √× = 0 13.2
        √=x = 0 13.2 33.6
        √(x) = 0 13.2 21.5 32.6
        √− = 0 13.2
        ∛−x = 0 12.7 27.7
        ∜−x = 0 12.7 27.7
        /− = 0 9.8
        /×b = 0 9.8 28.6 | 0 9.9 24.1
        a/×b = 0 11.6 21.5 40.2 | 0 11.7 21.5 35.8
        a/=b = 0 11.6 21.5 41.9
        a/(b) = 0 11.6 21.5 29.8 40.9
        a/(−b) = 0 11.6 21.5 29.8 44.8 55.9
        ∀= = 0 12.6
        ∃+x = 0 16.2 35.5
        ¬−x = 0 19.4 38.8
        ¬+x = 0 19.4 38.8
        ^+x = 0 15.5 34.9
        _+x = 0 11.9 31.2
        ~+x = 0 18.7 38
        ∑+x = 0 18.6 38
        ∑×x = 0 18.6 37.3 | 0 14.2 28.5
        ∑=x = 0 19.7 40.2
        ∏−x = 0 20.6 40.1
        ∆−x = 0 16.3 35.8
        ⋃+x = 0 19.9 39.2
        ∫×x = 0 20.3 39 | 0 15.9 30.1
        ∫=x = 0 21.4 41.9
        ∫) = 0 15.8
        ∫(x) = 0 15.8 24.1 35.3
        ∫∫ = 0 15.8
        ∫… = 0 19.1
        ∫, = 0 15.8
        ∫/x = 0 15.8 25.7
        x/∫y = 0 11.3 21.1 37
        ∫|x| = 0 15.8 22.2 33.4
        5−3 = 0 15.5 34.9
        5−3=2 = 0 15.5 34.9 51.5 72
        5×3 = 0 15.5 34.2 | 0 11.2 25.5
        5⋅3 = 0 15.5 25.6
        5. = 0 11
        5, = 0 11
        5,,5 = 0 11 18.5 22.6 | 0 11.2 18.6 26.1
        5..5 = 0 11 18.5 22.6 | 0 11.2 18.6 26.1
        5.5.5 = 0 11 15.1 26.3 30.4
        a5,5b = 0 11.2 22.2 26.3 37.3
        5,a5 = 0 11 18.5 29.6
        5,5,a = 0 11 15.1 26.3 33.7
        5;5 = 0 11 19.7
        5:5 = 0 11 19.7
        5!5 = 0 11 20.2
        5?5 = 0 11 22.8
        5‐5 = 0 11 21
        a‐b = 0 11.6 21.6
        a‐−b = 0 11.6 21.6 36.6
        5,−5 = 0 11 18.5 33.5
        5.−5 = 0 11 18.5 33.5
        5.+x = 0 11 18.5 33.5
        5.x = 0 11 18.5
        5.(x) = 0 11 18.5 26.8 38
        5,(x) = 0 11 18.5 26.8 38
        (5),5 = 0 8.3 19.3 27.7 31.8 | 0 8.3 19.3 27.6 35.1
        (5).5 = 0 8.3 19.3 27.7 31.8 | 0 8.3 19.3 27.6 35.1
        5,½ = 0 11 18.5
        ½,5 = 0 17.9 25.2
        ²,³ = 0 8.2 15.6
        ⅇ−x = 0 14.8 34.2
        ⅈ+x = 0 11.4 30.8
        ⅇx = 0 10.4
        xⅆⅆy = 0 14.6 30.1 42.4
        a⇒−b = 0 17.2 40.1 55.1
        a∈−b = 0 17.2 35.2 50.2
        a|=b = 0 11.6 23.5 44
        a|+b = 0 11.6 22.4 41.8
        ||−b = 0 6.4 17.2 36.5
        ‖−b = 0 15 34.4
        a‖+b = 0 11.6 26.6 46.1
        a″−b = 0 11.2 24.2 43.6
        a′=b = 0 11.2 21.8 42.4
        a″b = 0 11.2 19.8
        a%b = 0 11.2 29
        a°b = 0 11.2 18.7
        a∅b = 0 11.2 23.8
        a∇b = 0 11.2 23.4
        a∂b = 0 11.2 22.3
        a∞b = 0 11.2 28.2
        aℝb = 0 11.2 26
        a⊤b = 0 11.2 24.5
        a⊥−b = 0 17.2 36 51
        A∧¬B = 0 17.3 33.6 48.6
        A∨∃x = 0 17.3 33.6 45.4
        ∀x∈A:x>0 = 0 12.6 29.4 47.4 60.2 68.9 85.7 106.2
        f:x↦x = 0 11.6 20.2 37 60
        a∤b = 0 17.2 30.2
        a≮b = 0 17.2 37.7
        a⊬b = 0 17.2 37.1
        =.a = 0 15 22.3
        +.a = 0 15 22.3
        a+.5 = 0 16.1 35.5 39.6
        a=.5 = 0 17.2 37.7 41.8
        (.5) = 0 8.3 12.4 23.5
        (.a) = 0 8.3 15.7 27.4
        (,5) = 0 8.3 12.4 23.5 | 0 8.3 15.7 26.9
        a/.5 = 0 11.6 21.5 25.6
        a/,5 = 0 11.6 21.5 25.6 | 0 11.7 21.5 28.8
        |.5| = 0 6.4 10.4 21.5
        |,5| = 0 6.4 10.4 21.5 | 0 6.4 13.8 25
        ±.5 = 0 15 19.1
        x′,5 = 0 10.7 15.8 23.3
        x′.5 = 0 10.7 15.8 23.3
        x!,5 = 0 11.3 20.3 24.4 | 0 11.3 17.1 24.5
        x!.5 = 0 11.3 20.3 24.4
        ∞,5 = 0 17 24.5
        ∞.5 = 0 17 24.5
        ²,5 = 0 8.2 15.6
        ².5 = 0 8.2 15.6
        α,5 = 0 12.6 20
        α.5 = 0 12.6 20
        %,5 = 0 17.9 25.2
        %.5 = 0 17.9 25.2
        (a),5 = 0 8.3 19.9 28.2 32.3 | 0 8.3 19.9 28.2 35.5
        (a).5 = 0 8.3 19.9 28.2 32.3 | 0 8.3 19.9 28.2 35.5
        (a),b = 0 8.3 19.9 28.2 35.6
        (a).b = 0 8.3 19.9 28.2 35.6
        (5),a = 0 8.3 19.3 27.7 35.2
        5),5 = 0 11 19.3 23.5 | 0 11.2 19.5 26.9
        ],5 = 0 7 11.2 | 0 7 14.5
        −,5 = 0 15 19.1 | 0 15 22.5
        =,5 = 0 20.5 24.6 | 0 15 22.5
        ….5 = 0 18.4 22.4
        …,5 = 0 18.4 22.4 | 0 18.4 25.8
        °,5 = 0 7.6 15
        °.5 = 0 7.6 15
        ½.5 = 0 17.9 25.2
        A.5 = 0 12.8 20.3
        ℝ.5 = 0 14.9 22.3
        ℝ,5 = 0 14.9 22.3
        ℵ,5 = 0 12 19.3
        5 ,5 = 0 15.5 19.6 | 0 15.6 22.9
        5 .5 = 0 15.5 19.6
        a .5 = 0 16.1 20.2
        a ,5 = 0 16.1 20.2 | 0 16.1 23.4
        5, 5 = 0 11 18.5
        5. 5 = 0 11 18.5
        5 . 5 = 0 15.5 22.9
        ⋅.5 = 0 10.1 14.2
        ×.5 = 0 18.7 22.8 | 0 14.3 18.4
        <.5 = 0 20.5 24.6
        ≤.5 = 0 20.5 24.6
        →.5 = 0 22.3 26.4
        ∑.5 = 0 14.2 18.2
        √.5 = 0 13.2 17.3
        ∫.5 = 0 15.8 19.9
        ∂.5 = 0 11.6 19.1
        ⅆ.5 = 0 12.2 16.3
        ⅆ,5 = 0 12.2 16.3 | 0 12.3 19.7
        #.5 = 0 12.4 16.4
        @,5 = 0 17.8 25.1
        &,5 = 0 13.8 17.9 | 0 13.8 21.3
        →,5 = 0 22.3 26.4 | 0 16.8 24.3
        a,5,b = 0 11.6 19.1 30.1 37.6
        (5,5) = 0 8.3 19.3 23.5 34.6
        5,5) = 0 11 15.1 26.3
        [5,5] = 0 7 18.1 22.2 33.2
        ⟨5,5⟩ = 0 7.2 18.2 22.3 33.5 | 0 7.2 18.4 22.6 33.6
        a,b,5 = 0 11.6 19.1 30.2 37.7
        a_5 = 0 11.6 19.1
        f.5 = 0 11.6 19
        5,5.5 = 0 11 15.1 26.3 30.4
        5.5,5 = 0 11 15.1 26.3 30.4
        é,5 = 0 9.7 17.2
        ß.5 = 0 12.1 19.6
        x̂,5 = 0 10.7 10.7 18.1
        =/b = 0 15 24.8
        +/b = 0 15 24.8
        …/b = 0 15.1 25
        ,/b = 0 4.1 13.9
        a/) = 0 11.6 21.5
        a/,b = 0 11.6 21.5 28.9
        a//b = 0 11.6 21.5 31.3
        (a)/b = 0 8.3 19.9 28.2 38
        a!/b = 0 11.6 17.4 27.2
        a×/b = 0 16.1 30.4 40.2 | 0 11.7 25.9 35.8
        a/|b| = 0 11.6 21.5 27.8 39
        a/√b = 0 11.6 21.5 34.7
        a/∑b = 0 11.6 21.5 35.6
        a/! = 0 11.6 21.5
        a\b = 0 11.6 21.5 | 0 11.2 21
        a/.b = 0 11.6 21.5 28.9
        a|/b = 0 11.6 18 27.8
        ./b = 0 4.1 13.9
        a/⋯b = 0 11.6 24.7 45.2
        /a = 0 9.8
        a/;b = 0 11.6 21.5 30
        a/+ = 0 11.6 21.5
        a/× = 0 11.6 21.5
        a/a/a = 0 11.6 21.5 33.1 43
        a∕b = 0 16.1 30.8
        a∕−b = 0 16.1 30.8 45.8
        a⁄b = 0 16.1 31.6
        a⁄−b = 0 16.1 31.6 46.6
        =\b = 0 15 24.8 | 0 20.5 30.4
        (/) = 0 8.3 18.1
        a∘/b = 0 16.1 25 34.8
        a÷/b = 0 16.1 31.1 40.9
        a!=b = 0 11.6 22.9 43.4
        a!! = 0 11.6 17.4
        =!a = 0 20.5 29.5
        +!a = 0 15 24
        (!) = 0 8.3 14
        a!,b = 0 11.6 17.4 24.7
        a!;b = 0 11.6 17.4 25.9
        a!) = 0 11.6 17.4
        (a)! = 0 8.3 19.9 28.2
        a!(b) = 0 11.6 20.6 28.9 40.2
        (a)!(b) = 0 8.3 19.9 28.2 37.3 45.6 56.8
        a!b! = 0 11.6 20.6 31.9
        a!? = 0 11.6 17.4
        …!a = 0 18.4 27.4
        a,! = 0 11.6 19.1
        a!… = 0 11.6 20.6
        a!|b = 0 11.6 20.6 27
        5! = 0 11
        5!=5 = 0 11 22.3 42.8
        a!×b = 0 11.6 21.8 40.6 | 0 11.7 17.4 31.7
        a!−b = 0 11.6 21.8 41.2
        a! b = 0 11.6 25.1
        a ! = 0 16.1
        (a)? = 0 8.3 19.9 28.2
        (a)‐b = 0 8.3 19.9 28.2 38.2
        =? = 0 15
        a=? = 0 17.2 32.2
        a=?b = 0 17.2 32.2 43.9
        ?a = 0 11.8
        ?= = 0 11.8
        ?+a = 0 11.8 26.8
        a?,b = 0 11.6 23.4 30.8
        a?) = 0 11.6 23.4
        a+? = 0 11.6 26.6
        a+?b = 0 11.6 26.6 38.4
        a|? = 0 11.6 18
        …? = 0 18.4
        !? = 0 5.8
        a‐ = 0 11.6
        ‐a = 0 10
        a=‐b = 0 17.2 32.2 42.1
        a?(b) = 0 11.6 23.4 31.7 43
        √? = 0 13.2
        a/? = 0 11.6 21.5
        a.. = 0 11.6 15.7 | 0 11.7 19.1
        a,, = 0 11.6 15.7 | 0 11.7 19.1
        a., = 0 11.6 15.7 | 0 11.7 19.1
        a,. = 0 11.6 15.7 | 0 11.7 19.1
        a... = 0 11.6 19.1 23.2 | 0 11.7 19.1 26.5
        a,,, = 0 11.6 19.1 23.2 | 0 11.7 19.1 26.5
        a;. = 0 11.6 16.9 | 0 11.7 20.2
        a.; = 0 11.6 19.1
        a:. = 0 11.6 16.9 | 0 11.7 20.2
        a.: = 0 11.6 15.7 | 0 11.7 19.1
        a,… = 0 11.6 19.1
        a!. = 0 11.6 17.4
        a..! = 0 11.6 19.1 26.5
        (a..) = 0 8.3 19.9 27.4 34.8
        (a,,) = 0 8.3 19.9 27.4 34.8
        |a..| = 0 6.4 18 25.4 32.9
        a..=b = 0 11.6 19.1 26.5 47
        a..+b = 0 11.6 19.1 26.5 41.5
        a..) = 0 11.6 19.1 26.5
        k≠j.. = 0 17.2 37.7 45.2 49.3 | 0 17.2 37.7 45.3 52.8
        .. = 0 4.1 | 0 7.5
        ... = 0 7.4 11.5 | 0 7.5 14.9
        ,, = 0 4.1 | 0 7.5
        ,. = 0 4.1 | 0 7.5
        a. . = 0 11.6 15.7 | 0 11.7 19.1
        a, , = 0 11.6 15.7 | 0 11.7 19.1
        """;

    /// <summary>
    /// Text with equations in it on slides, 300 pt wide: the size of the text and of the equations, what these are made of, x or f (a over b), u (x
    /// raised to that fraction) and d (x lowered to it), " H " standing for text between two equations, and how far below the top of the text
    /// PowerPoint puts the baselines of its lines and of a line of 12 pt after it. The pieces of one equation in a line count as one for its height.
    /// </summary>
    const string Beside = """
        24 20 u = 25.9 43.1
        24 20 d = 20.4 45
        24 20 u+d = 27.5 53.4
        24 20 f+u = 27.5 48.9
        24 20 u H d = 22 45
        24 20 x = 22.5 40.1
        20 20 u+d = 27.5 53.5
        12 20 u+d = 27.5 53.4
        12 20 f+u = 27.5 48.9
        12 20 u H d = 22 45
        40 20 u+d = 34.5 59.4
        40 20 f+u = 37.5 59.4
        18 28 u+d = 38.4 70.2
        18 28 f+u = 38.4 63.9
        18 28 u H d = 30.8 58.5
        20 20 u+x+x+x+x+x+x+x+x+x+x+x = 26.8 50.7 67.1
        20 20 x+x+x+x+x+x+x+x+x+x+x+u = 18.9 50.8 67.1
        20 20 u+x+x+x+x+x+x+x+x+x+x+d = 26.8 50.9 77
        20 20 d+x+x+x+x+x+x+x+x+x+x+u = 19 60.6 77
        20 20 f+u+x+x+x+x+x+x+x+x+x+x = 27.5 56.5 72.9
        20 20 x+x+x+x+x+x+x+x+x+x+f+u = 18.9 51.6 72.9
        20 20 u+x+x+x H d+x+x+x+x = 22 52.6 69.1
        """;

    /// <summary>
    /// Equations of 18 pt on slides: the width of their box, l, c, r or g (centerGroup) for one alone and i for one among text, and the lines
    /// PowerPoint makes of them with the place of each from the left and that of its baseline from the top.
    /// </summary>
    const string Broken = """
        285.6 g [a=b+c+d−e+f+g+h=i+j+k] = 25.7 17.2 a=b+c+d−e+f+g+h / 25.7 38.1 =i+j+k
        185.6 g [a=b+c+d−e+f+g+h=i+j+k] = 15.8 17.2 a / 15.8 38.2 =b+c+d−e+f / 15.8 59.2 +g+h=i+j+k
        65.6 g [a=b+c+d−e+f+g+h=i+j+k] = 2.5 17.2 a / 2.5 38.2 =b+c / 2.5 59.3 +d−e / 2.5 80.4 +f+g / 2.5 101.5 +h / 2.5 122.7 =i+j / 2.5 143.6 +k
        285.6 g [a=b+c+d−e+f+g+h=i+j+k] = 25.7 17.2 a=b+c+d−e+f+g+h / 25.7 38.1 =i+j+k
        185.6 g [f(a+b+c+d+e+f+g+h+i+j)=1] = 0.1 17.2 f(a+b+c+d+e+f / 0.1 38.1 +g+h+i+j)=1
        105.6 g [a×b×c×d×e×f×g⋅h∈i→j] = 2.2 17.2 a×b×c×d×e / 2.2 38.2 ×f×g⋅h∈i / 2.2 59.2 →j
        105.6 g [a<b≤c<d≤e<f≤g] = 4.8 17.2 a<b≤c / 4.8 38.2 <d≤e<f / 4.8 59.2 ≤g
        285.6 l [a=b+c+d−e+f+g+h=i+j+k] = 0 17.2 a=b+c+d−e+f+g+h / 0 38.1 =i+j+k
        185.6 l [a=b+c+d−e+f+g+h=i+j+k] = 0.1 17.2 a / 0.1 38.2 =b+c+d−e+f / 0.1 59.2 +g+h=i+j+k
        65.6 l [a=b+c+d−e+f+g+h=i+j+k] = 0.1 17.2 a / 0.1 38.2 =b+c / 0.1 59.3 +d−e / 0.1 80.4 +f+g / 0.1 101.5 +h / 0.1 122.7 =i+j / 0.1 143.6 +k
        285.6 l [a=b+c+d−e+f+g+h=i+j+k] = 0 17.2 a=b+c+d−e+f+g+h / 0 38.1 =i+j+k
        185.6 l [f(a+b+c+d+e+f+g+h+i+j)=1] = 0.1 17.2 f(a+b+c+d+e+f / 0.1 38.1 +g+h+i+j)=1
        105.6 l [a×b×c×d×e×f×g⋅h∈i→j] = 0.1 17.2 a×b×c×d×e / 0.1 38.2 ×f×g⋅h∈i / 0.1 59.2 →j
        105.6 l [a<b≤c<d≤e<f≤g] = 0.1 17.2 a<b≤c / 0.1 38.2 <d≤e<f / 0.1 59.2 ≤g
        285.6 c [a=b+c+d−e+f+g+h=i+j+k] = 25.7 17.2 a=b+c+d−e+f+g+h / 100.2 38.1 =i+j+k
        185.6 c [a=b+c+d−e+f+g+h=i+j+k] = 87.5 17.2 a / 15.8 38.2 =b+c+d−e+f / 17.5 59.2 +g+h=i+j+k
        65.6 c [a=b+c+d−e+f+g+h=i+j+k] = 27.6 17.2 a / 3.3 38.2 =b+c / 3.2 59.3 +d−e / 2.5 80.4 +f+g / 18.9 101.5 +h / 6.3 122.7 =i+j / 18.9 143.6 +k
        285.6 c [a=b+c+d−e+f+g+h=i+j+k] = 25.7 17.2 a=b+c+d−e+f+g+h / 100.3 38.1 =i+j+k
        185.6 c [f(a+b+c+d+e+f+g+h+i+j)=1] = 0.1 17.2 f(a+b+c+d+e+f / 14 38.1 +g+h+i+j)=1
        105.6 c [a×b×c×d×e×f×g⋅h∈i→j] = 2.2 17.2 a×b×c×d×e / 3.5 38.2 ×f×g⋅h∈i / 39.3 59.2 →j
        105.6 c [a<b≤c<d≤e<f≤g] = 14.6 17.2 a<b≤c / 4.8 38.2 <d≤e<f / 37.9 59.2 ≤g
        285.6 r [a=b+c+d−e+f+g+h=i+j+k] = 51.4 17.2 a=b+c+d−e+f+g+h / 200.6 38.1 =i+j+k
        185.6 r [a=b+c+d−e+f+g+h=i+j+k] = 175.1 17.2 a / 31.5 38.2 =b+c+d−e+f / 34.9 59.2 +g+h=i+j+k
        65.6 r [a=b+c+d−e+f+g+h=i+j+k] = 55.2 17.2 a / 6.6 38.2 =b+c / 6.3 59.3 +d−e / 4.9 80.4 +f+g / 37.8 101.5 +h / 12.5 122.7 =i+j / 37.7 143.6 +k
        285.6 r [a=b+c+d−e+f+g+h=i+j+k] = 51.4 17.2 a=b+c+d−e+f+g+h / 200.6 38.1 =i+j+k
        185.6 r [f(a+b+c+d+e+f+g+h+i+j)=1] = 0.2 17.2 f(a+b+c+d+e+f / 27.8 38.1 +g+h+i+j)=1
        105.6 r [a×b×c×d×e×f×g⋅h∈i→j] = 4.5 17.2 a×b×c×d×e / 7.1 38.2 ×f×g⋅h∈i / 78.7 59.2 →j
        105.6 r [a<b≤c<d≤e<f≤g] = 29.1 17.2 a<b≤c / 9.5 38.2 <d≤e<f / 75.8 59.2 ≤g
        285.6 i Text before [a=b+c+d−e+f+g+h=i+j+k] and after it = 0 16.9 Textbeforea=b+c+d−e+f+ / 0 38.5 g+h=i+j+kandafterit
        185.6 i Text before [a=b+c+d−e+f+g+h=i+j+k] and after it = 0.1 16.9 Textbeforea=b+c+ / 0.1 38.8 d−e+f+g+h= / 0.1 59.7 i+j+kandafterit
        105.6 i Text [a=b+c+d−e+f+g+h=i+j+k] after it = 0.1 16.9 Texta=b+ / 0.1 38.8 c+d−e+ / 0.1 59.8 f+g+h= / 0.1 80.8 i+j+k / 0.1 102.3 afterit
        285.6 g [a=b+c+d−e+f+g+h=i+j+k] = 25.7 17.2 a=b+c+d−e+f+g+h / 25.7 38.1 =i+j+k
        185.6 i A [f(a+b+c+d+e+f+g+h+i+j)=1] = 0.1 17 Af(a+b+c+d+ / 0.1 38.8 e+f+g+h+i+ / 0.1 59.7 j)=1
        285.6 i Text before [a=b+c+d−e+f+g+h=i+j+k] after = 0 17 Textbeforea=b+c+d−e+f+ / 0 38.6 g+h=i+j+kafter
        95.6 g [a/b/c/d/e/f/g/h/i/j/k/l] = 3 17.2 a/b/c/d/e / 3 38.2 /f/g/h/i/j / 3 59.2 /k/l
        95.6 g [a×b/c×d/e×f/g×h/i×j/k] = 1.2 17.2 a×b/c×d/e / 1.2 38.2 ×f/g×h/i / 1.2 59.2 ×j/k
        95.6 g [a+b/c/d/e/f/g/h/i/j/k] = 3 17.2 a / 3 38.2 +b/c/d/e / 3 59.3 /f/g/h/i/j / 3 80.3 /k
        95.6 g [a=b×c×d×e×f×g×h×i×j×k] = 1.4 17.2 a / 1.4 38.2 =b×c×d / 1.4 59.3 ×e×f×g×h / 1.4 80.3 ×i×j×k
        95.6 i T [a=b×c×d×e×f×g×h×i×j×k] e = 0.1 16.9 Ta= / 0.1 38.8 b×c×d×e× / 0.1 59.8 f×g×h×i× / 0.1 80.8 j×ke
        95.6 i T [a+b/c/d/e/f/g/h/i/j/k] e = 0.1 16.9 Ta+ / 0.1 38.8 b/c/d/e/f/ / 0.1 59.7 g/h/i/j/ke
        95.6 g [a⋅b⋅c⋅d⋅e⋅f⋅g⋅h⋅i⋅j⋅k⋅l⋅m] = 2.9 17.2 a⋅b⋅c⋅d / 2.9 38.2 ⋅e⋅f⋅g⋅h / 2.9 59.3 ⋅i⋅j⋅k⋅l / 2.9 80.3 ⋅m
        95.6 i T [a⋅b⋅c⋅d⋅e⋅f⋅g⋅h⋅i⋅j⋅k⋅l⋅m] e = 0 17 Ta⋅b⋅c⋅ / 0 38.8 d⋅e⋅f⋅g⋅ / 0 59.8 h⋅i⋅j⋅k⋅ / 0 80.8 l⋅me
        95.6 g [a÷b÷c÷d÷e÷f÷g÷h÷i] = 2.2 17.2 a÷b÷c / 2.2 38.2 ÷d÷e÷f / 2.2 59.2 ÷g÷h÷i
        95.6 i T [a∘b∘c∘d∘e∘f∘g∘h∘i] e = 0 17 Ta∘b∘c∘ / 0 38.8 d∘e∘f∘ / 0 59.7 g∘h∘ie
        95.6 g [−a−b−c−d−e−f−g] = 2.3 17.2 −a−b−c / 2.3 38.2 −d−e−f / 2.3 59.2 −g
        95.6 g [aaaaaaaa×bbbbbbb=ccccc] = 7 17.2 aaaaaaaa / 7 38.2 ×bbbbbbb / 7 59.2 =ccccc
        95.6 g [aaaaaaaa+bbbbbbb×ccccc] = 4.8 17.2 aaaaaaaa / 4.8 38.2 +bbbbbbb / 4.8 59.2 ×ccccc
        75.6 i i [a×b×c×d×e×f×g×h×i×j×k] e = 0 16.8 i / 0 38.8 a×b×c× / 0 59.8 d×e×f× / 0 80.9 g×h×i× / 0 101.9 j×ke
        75.6 i ii [a×b×c×d×e×f×g×h×i×j×k] e = 0 16.8 ii / 0 38.8 a×b×c× / 0 59.8 d×e×f× / 0 80.9 g×h×i× / 0 101.9 j×ke
        75.6 i iiii [a/b/c/d/e/f/g/h/i/j/k] e = 0 16.8 iiii / 0 38.8 a/b/c/ / 0 59.8 d/e/f/ / 0 80.9 g/h/i/j/ / 0 101.9 ke
        75.6 i iiiiiiii [a/b/c/d/e/f/g/h/i/j/k] e = 0 16.8 iiiiiiii / 0 38.8 a/b/c/ / 0 59.8 d/e/f/ / 0 80.9 g/h/i/j/ / 0 101.9 ke
        75.6 i iiiiiiii [a×b] e = 0 17 iiiiiiiia×b / 0 38.5 e
        75.6 i iiiiiiiiiiii [a×b] e = 0.1 16.9 iiiiiiiiiiii / 0.1 38.6 a×be
        75.6 i iiii iiii [a×b] e = 0.1 17 iiiiiiiia×b / 0.1 38.5 e
        """;
}
