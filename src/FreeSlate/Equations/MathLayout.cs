using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Text;

namespace FreeSlate.Equations;

/// <summary>The formatting a math run takes from its run properties: size in points and color.</summary>
/// <summary>A math run's size and color, and the text font its normal text (m:nor) is set in, if any.</summary>
public readonly record struct MathRunStyle(double Size, RgbColor Color, FontData? Font = null);

/// <summary>
/// Lays out Office Math (OMML, catalog: text.math) with the OpenType MATH table of the math font, the way TeX and
/// MathML Core do: atoms of runs, fractions, scripts, radicals, n-ary operators, delimiters, matrices, accents, bars,
/// group characters, limits, functions and boxes, spaced by their classes, in display, text, script and
/// script-script levels.
/// </summary>
public sealed class MathLayout
{
    public static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    readonly FontData font;
    readonly MathTable table;
    readonly Func<XElement?, MathRunStyle> runStyle;
    readonly XName runProperties;

    /// <param name="runStyle">Size and color of a math run from its run properties (null: the paragraph's).</param>
    /// <param name="runProperties">The run properties of math runs: a:rPr in presentations (the default), w:rPr in documents.</param>
    public MathLayout(FontData font, MathTable table, Func<XElement?, MathRunStyle> runStyle, XName? runProperties = null)
    {
        this.font = font;
        this.table = table;
        this.runStyle = runStyle;
        this.runProperties = runProperties ?? A + "rPr";
    }

    /// <summary>
    /// Whether the equation is Word's, which differs from PowerPoint's where measured: delimiters grow to the content's
    /// height rather than twice its reach from the axis, radicals and boxes as Word sets them (Radical, BorderBox).
    /// </summary>
    public bool Word { get; init; }

    /// <summary>Where integrals and the other n-ary operators put their limits when m:limLoc does not say (subSup, undOvr).</summary>
    public string IntegralLimits { get; init; } = "subSup";
    public string NaryLimits { get; init; } = "undOvr";

    enum Level { Display, Text, Script, ScriptScript }

    /// <param name="Inline">The equation is inline (m:oMath in a line of text) rather than display (m:oMathPara).</param>
    readonly record struct Env(Level Level, bool Cramped, bool Inline)
    {
        /// <summary>The level of superscripts and limits.</summary>
        public Env Sup => this with { Level = Level <= Level.Text ? Level.Script : Level.ScriptScript };

        /// <summary>The level of subscripts (cramped).</summary>
        public Env Sub => Sup with { Cramped = true };

        /// <summary>
        /// The numerator's level. Inline, a level smaller each time, as in TeX; in display equations Office keeps the
        /// size (measured: nested fractions stay full size, with the shifts of text style, and a fraction in a
        /// superscript keeps the script size).
        /// </summary>
        public Env Num => this with
        {
            Level = Level switch
            {
                Level.Display => Level.Text,
                Level.Text when Inline => Level.Script,
                Level.Script when Inline => Level.ScriptScript,
                var same => same,
            },
        };

        /// <summary>The denominator's level (cramped).</summary>
        public Env Den => Num with { Cramped = true };

        public Env Crampd => this with { Cramped = true };
    }

    /// <summary>
    /// TeX's classes of atoms, and four of Office's own (see <see cref="Spacing"/>): an ellipsis, a slash, an exclamation mark, and a full
    /// stop on its left in Word.
    /// </summary>
    enum AtomClass { Ord, Op, Bin, Rel, Open, Close, Punct, Inner, Dots, Slash, Bang, Stop }

    /// <summary>An atom of a row; its right side may space like another class (a delimited group: open, then close).</summary>
    sealed record Atom(MathItem Item, AtomClass Class)
    {
        public AtomClass Right { get; init; } = Class;

        /// <summary>An alignment point of an equation array row (an "&amp;" in its text), not drawn.</summary>
        public bool Marker { get; init; }

        /// <summary>A function's name: at least a thin space follows it, also before an opening delimiter.</summary>
        public bool FunctionName { get; init; }

        /// <summary>The end of a box set in the row (a function's argument): an italic letter keeps its correction.</summary>
        public bool Closes { get; init; }

        /// <summary>A sign rather than a letter or a digit, whatever its class has become: an italic letter before it keeps its correction.</summary>
        public bool Sign { get; init; }
    }

    /// <summary>
    /// An equation (m:oMath) in display style (inside m:oMathPara) or inline, with the math leading above it
    /// (measured: Office's equations stand MathLeading below the top of their line). A display equation reaches at
    /// least the math font's ascent and descent (measured: lines of letters with and without ascenders sit at the
    /// same height).
    /// </summary>
    public MathItem Equation(XElement oMath, bool display)
    {
        var size = Size(oMath);
        var item = Sequence(oMath.Elements(), new Env(display ? Level.Display : Level.Text, false, !display), size);
        return Finished(item, display, size);
    }

    MathItem Finished(MathItem item, bool display, double size)
    {
        item.Ascent += U(table.MathLeading, size);
        // An equation is at least as high as the math font's ascent with its line gap above the baseline and its
        // descent below, displayed or inline (measured by agent AJ in Word's PDFs of LibreOffice's extras-ooxmlexport/
        // math-color: seven baselines within 0.08 pt with Cambria Math's 1593 + 353 units above, 11.40 pt at 12 pt, not
        // 11.10; agent BM in tdf130907: an inline equation's line as high as a displayed one's, 22.22 pt apart; docx/local/
        // mph-24-*: 76.1 -> 89.6 % and more).
        item.Ascent = Math.Max(item.Ascent, (font.Ascent + font.LineGap) * size);
        item.Descent = Math.Max(item.Descent, font.Descent * size);
        return item;
    }

    /// <summary>
    /// A display equation broken into lines: the first no wider than <paramref name="width"/>, the others no wider
    /// than that less <paramref name="indent"/>, at the binary and relation operators of its top level, which keep
    /// their spacing at the start of a line (measured: Word breaks a long sum before a "+" and indents the next line
    /// by m:wrapIndent). An equation that fits, or has nowhere to break, stays one line.
    /// </summary>
    /// <param name="binary">
    /// Where a line breaks at a binary operator (m:brkBin): before it, after it, or at both (repeat), a repeated minus
    /// shown as <paramref name="subtraction"/> says (m:brkBinSub: "--", "-+" or "+-", the sign at the end and the one
    /// at the start; measured with docx/local/mathset-a to -c).
    /// </param>
    public List<MathItem> EquationLines(XElement oMath, double width, double indent, string binary = "before", string subtraction = "--")
    {
        var whole = Equation(oMath, true);
        if (whole.Width <= width + 0.01)
            return [whole];
        var size = Size(oMath);
        var env = new Env(Level.Display, false, false);
        var atoms = new List<Atom>();
        var sources = new Dictionary<MathItem, XElement>(ReferenceEqualityComparer.Instance);
        foreach (var element in oMath.Elements())
        {
            foreach (var atom in Atoms(element, env, size))
            {
                atoms.Add(atom);
                sources[atom.Item] = element;
            }
        }
        Ready(atoms, Sized(size, env));
        // Segments from one operator to the next: the places a line may end.
        var segments = new List<List<(Atom Atom, XElement Source)>>();
        foreach (var atom in atoms)
        {
            if (segments.Count == 0 || atom.Class is AtomClass.Bin or AtomClass.Rel && segments[^1].Count > 0)
                segments.Add([]);
            segments[^1].Add((atom, sources.GetValueOrDefault(atom.Item, oMath)));
        }
        if (segments.Count < 2)
            return [whole];
        // A binary operator again as another sign: its run with the sign as its text.
        Atom Sign((Atom Atom, XElement Source) op, char sign)
        {
            if (op.Source.Name != M + "r")
                return op.Atom;
            var run = new XElement(op.Source);
            run.Elements(M + "t").Remove();
            run.Add(new XElement(M + "t", sign.ToString()));
            return Run(run, env).FirstOrDefault() ?? op.Atom;
        }
        var lines = new List<MathItem>();
        var current = segments[0].Select(a => a.Atom).ToList();
        for (var k = 1; k < segments.Count; k++)
        {
            var limit = lines.Count == 0 ? width : width - indent;
            var segment = segments[k].Select(a => a.Atom).ToList();
            var candidate = current.Concat(segment).ToList();
            if (Row(candidate, env, size, ready: true).Width <= limit + 0.01)
            {
                current = candidate;
                continue;
            }
            var op = segments[k][0];
            if (op.Atom.Class == AtomClass.Bin && binary is "after" or "repeat")
            {
                var minus = op.Source.Value.Trim() is "\u2212" or "-";
                var (atEnd, atStart) = binary == "repeat" && minus && subtraction.Length == 2
                    ? (Sign(op, subtraction[0] == '+' ? '+' : '\u2212'), Sign(op, subtraction[1] == '+' ? '+' : '\u2212'))
                    : (op.Atom, op.Atom);
                lines.Add(Finished(Row([.. current, atEnd], env, size, ready: true), true, size));
                current = binary == "repeat" ? [atStart, .. segment.Skip(1)] : segment.Skip(1).ToList();
            }
            else
            {
                lines.Add(Finished(Row(current, env, size, ready: true), true, size));
                current = segment;
            }
        }
        lines.Add(Finished(Row(current, env, size, ready: true), true, size));
        return lines;
    }

    /// <summary>
    /// A display equation of a slide in lines no wider than the room there is for it: broken before an operator of its top level, before the last
    /// relation that lets the line fit, without one before the last other operator, and before a multiplication sign or a slash only where there is no
    /// other place (measured with PowerPoint: sixty lines of twelve equations in boxes 80 to 300 pt wide). The space before the operator that
    /// begins a line is not drawn but counts. An equation without such a place stays whole.
    /// </summary>
    public List<MathItem> DisplayLines(XElement oMath, double room)
    {
        var size = Size(oMath);
        var env = new Env(Level.Display, false, false);
        var atoms = oMath.Elements().SelectMany(element => Atoms(element, env, size)).ToList();
        var em = Sized(size, env);
        Ready(atoms, em);
        var lines = new List<MathItem>();
        var start = 0;
        do
        {
            var lead = start > 0 ? Spacing(AtomClass.Ord, atoms[start].Class, env) * em / 18 : 0;
            bool Fits(int end) => Row(atoms[start..end], env, size, ready: true).Width + lead <= room + 0.01;
            var end = atoms.Count;
            if (!Fits(end))
            {
                // The last place of each kind, a relation, another operator and a multiplication sign or slash, or the first of all where none fits.
                var places = new int[3];
                for (var i = start + 1; i < atoms.Count; i++)
                {
                    var kind = atoms[i].Class switch { AtomClass.Rel => 0, AtomClass.Bin => 1, AtomClass.Slash => 2, _ => -1 };
                    if (kind < 0)
                        continue;
                    var fits = Fits(i);
                    if (fits || places.All(p => p == 0))
                        places[kind] = i;
                    if (!fits)
                        break;
                }
                end = places.FirstOrDefault(p => p > 0, atoms.Count);
            }
            lines.Add(Finished(Row(atoms[start..end], env, size, ready: true), true, size));
            start = end;
        }
        while (start < atoms.Count);
        return lines;
    }

    /// <summary>
    /// An equation in a line of a slide's text in the pieces a line may end behind: each ends after an operator or a relation of its top level,
    /// with the space that follows it (measured with PowerPoint, which fills the lines without preferring any of them). A line ends behind a
    /// multiplication sign or a slash only where what stands between two other operators is longer than a line.
    /// </summary>
    public List<Equation> Pieces(XElement oMath)
    {
        var size = Size(oMath);
        var env = new Env(Level.Text, false, true);
        var atoms = oMath.Elements().SelectMany(element => Atoms(element, env, size)).ToList();
        Ready(atoms, Sized(size, env));
        var row = (ListItem)Row(atoms, env, size, ready: true);
        var pieces = new List<Equation>();
        var piece = new ListItem();
        var left = 0.0;
        for (var i = 0; i < atoms.Count; i++)
        {
            var (item, x, y) = row.Children[i];
            piece.Add(item, x - left, y);
            if (i + 1 < atoms.Count && atoms[i].Class is not (AtomClass.Bin or AtomClass.Rel or AtomClass.Slash))
                continue;
            var right = i + 1 < atoms.Count ? row.Children[i + 1].X : row.Width;
            piece.Width = right - left;
            pieces.Add(new Equation(Finished(piece, false, size)) { Size = size, Trailing = i + 1 < atoms.Count ? right - x - item.Width : 0, Ends = atoms[i].Class != AtomClass.Slash, Whole = row });
            (piece, left) = (new ListItem(), right);
        }
        return pieces.Count > 0 ? pieces : [new Equation(Finished(row, false, size)) { Size = size }];
    }

    // ------------------------------------------------------------------ sequences and spacing

    /// <summary>The size of the base text where a construct has no run of its own: its control properties, else the first run's.</summary>
    public double Size(XElement element)
    {
        var rPr = element.Descendants(M + "ctrlPr").Select(c => c.Element(runProperties)).FirstOrDefault(r => r != null)
                  ?? element.Descendants(M + "r").Select(r => r.Element(runProperties)).FirstOrDefault(r => r != null);
        return runStyle(rPr).Size;
    }

    double Scale(Env env) => env.Level switch
    {
        Level.Script => table.ScriptPercentScaleDown / 100.0,
        Level.ScriptScript => table.ScriptScriptPercentScaleDown / 100.0,
        _ => 1,
    };

    /// <summary>
    /// The size of a level from its base size: scripts and their scripts take the font's percentages of it in whole
    /// half points down, as Word sets them (scratch/triage/2026-10-14_agents AB-3, Word's PDFs: Cambria Math's 73 and
    /// 60 % of 12 pt print 8.5 and 7 pt, of 14 pt 10 and 8, of 11 pt 8 and 6.5, of 20 pt 14.5; docx/generated/
    /// equations, docx/external/libreoffice/extras-ooxmlexport/2120112713, math-lim, math-font-size).
    /// </summary>
    double Sized(double size, Env env) => env.Level is Level.Script or Level.ScriptScript ? Math.Floor(2 * size * Scale(env) + 1e-9) / 2 : size;

    /// <summary>Font units at the size of a level (points).</summary>
    double U(int units, double size) => units * size / font.UnitsPerEm;

    MathItem Sequence(IEnumerable<XElement> elements, Env env, double size, bool closes = true)
    {
        var atoms = new List<Atom>();
        foreach (var element in elements)
            atoms.AddRange(Atoms(element, env, size));
        return Row(atoms, env, size, closes: closes);
    }

    /// <summary>The atoms of one element of a sequence.</summary>
    IEnumerable<Atom> Atoms(XElement element, Env env, double size)
    {
        if (element.Name.Namespace != M)
            return [];
        switch (element.Name.LocalName)
        {
            case "r":
                return Run(element, env, construct: size);
            case "f":
                return [new Atom(Fraction(element, env, Size(element)), AtomClass.Inner)];
            case "sSup" or "sSub" or "sSubSup":
                return [Scripts(element, env, Size(element))];
            case "sPre":
                return [new Atom(PreScripts(element, env, Size(element)), AtomClass.Ord)];
            case "rad":
                return [new Atom(Radical(element, env, Size(element)), AtomClass.Ord) { Right = Ending(element, env, size) }];
            case "nary":
                return [Nary(element, env, Size(element))];
            case "d":
            {
                // With delimiters grown well past their own size the group spaces as an inner atom on both sides: a
                // thin space before an ordinary atom (measured with docx/local/mti-*, mth-*: ")" grown to 1.8 times
                // its height and more before "x" 1.7 to 1.85 pt in Cambria Math 11, displayed and inline; grown to 1.3
                // times or not at all none) and after an ordinary or closing one (mtl-*: "x", "(a)" and a closing
                // angle bracket before (x over y) 3/18 em apart, before (1) none; after "+", "=" and "," as before (1);
                // docx/external/libreoffice/extras-ooxmlexport/math-d).
                var (delimited, tall) = Delimited(element, env, Size(element));
                return [new Atom(delimited, tall ? AtomClass.Inner : AtomClass.Open) { Right = tall ? AtomClass.Inner : AtomClass.Close }];
            }
            case "m":
                return [new Atom(Matrix(element, env, Size(element)), AtomClass.Ord)];
            case "eqArr":
                return [new Atom(EquationArray(element, env, Size(element)), AtomClass.Ord)];
            case "acc":
                return [new Atom(Accent(element, env, Size(element)), AtomClass.Ord)];
            case "bar":
                return [new Atom(Bar(element, env, Size(element)), AtomClass.Ord)];
            // Group characters and limits space like ordinary atoms (measured: Office keeps a binary operator after
            // an underbrace with a limit binary).
            case "groupChr":
                return [new Atom(GroupCharacter(element, env, Size(element)), AtomClass.Ord)];
            case "limLow" or "limUpp":
                return [new Atom(Limit(element, env, Size(element)), AtomClass.Ord)];
            case "func":
                return Function(element, env, size);
            case "box":
                return [new Atom(Sequence(Child(element, "e"), env, size), AtomClass.Ord)];
            case "borderBox":
                return [new Atom(BorderBox(element, env, Size(element)), AtomClass.Ord) { Right = Ending(element, env, size) }];
            case "phant":
                return [new Atom(Phantom(element, env, size), AtomClass.Ord)];
            case "e" or "oMath":
                return [new Atom(Sequence(element.Elements(), env, size), AtomClass.Ord)];
            default:
                return [];
        }
    }

    static IEnumerable<XElement> Child(XElement element, string name) => element.Element(M + name)?.Elements() ?? [];

    /// <summary>
    /// An argument of a construct (a script, a limit); one that is there but empty keeps the room of the placeholder
    /// Office shows for it while editing (measured: an integral with an empty upper limit, 0.9 em wide and 0.8 em
    /// tall at the limit's size).
    /// </summary>
    MathItem Argument(XElement element, string name, Env env, double baseSize)
    {
        if (element.Element(M + name) is { } argument && !HasContent(argument))
        {
            var em = Sized(baseSize, env);
            return new SpaceItem { Width = 0.9 * em, Ascent = 0.8 * em };
        }
        return Sequence(Child(element, name), env, baseSize);
    }

    /// <summary>
    /// A construct's base (m:e); one that is there but empty keeps the room of the placeholder Office shows for it
    /// (measured with docx/local/mph-11-*, mph-24-*: inside braces or each part between parentheses, under a sum,
    /// a root or an accent, after a function's name and before a superscript 0.92 em wide; docx/external/
    /// libreoffice/extras-ooxmlexport/2120112713_OpenBrace, tdf158023_export, math-placeholders).
    /// </summary>
    MathItem Base(XElement element, Env env, double baseSize, bool closes = true) =>
        element.Element(M + "e") is { } e && !HasContent(e) ? Placeholder(env, baseSize) : Sequence(Child(element, "e"), env, baseSize, closes);

    /// <summary>The room of an empty base's placeholder.</summary>
    SpaceItem Placeholder(Env env, double baseSize)
    {
        var em = Sized(baseSize, env);
        return new SpaceItem { Width = 0.92 * em, Ascent = 0.8 * em };
    }

    /// <summary>Whether an argument shows anything: text in a run, or a construct (which has placeholders of its own).</summary>
    static bool HasContent(XElement argument) =>
        argument.Elements().Any(e => e.Name.Namespace == M && e.Name.LocalName switch
        {
            "r" => e.Elements(M + "t").Any(t => t.Value.Length > 0),
            "argPr" or "ctrlPr" => false,
            _ => true,
        });

    static string? Property(XElement element, string properties, string name) =>
        (string?)element.Element(M + properties)?.Element(M + name)?.Attribute(M + "val");

    static bool On(string? value, bool fallback) => value switch { null => fallback, "off" or "0" or "false" => false, _ => true };

    /// <summary>
    /// Atoms side by side with the space their classes call for (TeX's table: thin, medium and thick spaces of 3, 4
    /// and 5/18 em; most of them only at display and text level), binary operators that cannot be binary turned
    /// into ordinary atoms.
    /// </summary>
    /// <param name="closes">
    /// Whether a box ends after the row (the equation, a delimiter's, a fraction's part, an accented base, a script),
    /// which keeps its last letter's italic correction; not after an n-ary's operand (LibreOffice's extras-ooxmlexport/
    /// math-nary: an equation ending in a sum over x centered as without x's correction; math-lim: one ending in a
    /// function's argument x centered with it).
    /// </param>
    /// <param name="ready">Whether the atoms are those of <see cref="Ready"/> already (the lines of a broken equation).</param>
    MathItem Row(List<Atom> atoms, Env env, double size, bool closes = true, bool ready = false)
    {
        var em = Sized(size, env);
        if (!ready)
            Ready(atoms, em);
        var row = new ListItem();
        var x = 0.0;
        for (var i = 0; i < atoms.Count; i++)
        {
            // Spaces typed in a run stand as they are, see Across for the spacing of the classes around them.
            if (i > 0 && !IsSpace(atoms[i - 1]) && !IsSpace(atoms[i]))
                x += Math.Max(Spacing(atoms[i - 1].Right, atoms[i].Class, env), atoms[i - 1].FunctionName ? 3 : 0) * em / 18;
            else if (i > 0 && IsSpace(atoms[i]) != IsSpace(atoms[i - 1]))
                x += Across(i);
            if (!Word && i > 0 && atoms[i].Item is GlyphItem { Stretched: false } sign && atoms[i - 1].Item is GlyphItem { Stretched: false } last
                && sign.Size == last.Size && Math.Abs(row.Children[^1].X + last.Width - x) < 1e-6)
                sign.Into = last.Into + last.Width;
            row.Add(atoms[i].Item, x, 0);
            x += atoms[i].Item.Width;
            // An italic letter before a sign or a construct (scripts, a
            // fraction, …) keeps its italic correction, before another letter none (measured with docx/local/mth-*:
            // x+, y=, f(, x), c) at 11 pt within 0.06 pt of Cambria Math's corrections; xy and ac without;
            // powertools/RP/RP013: π before r² 0.32 pt), an integral and the letters of differentials always, and so
            // does the last letter of a row, whose box ends after
            // it: before a closing delimiter or separator, under a fraction's bar, under an accent, at the end of a
            // script and of the equation (LibreOffice's extras-ooxmlexport/math-d: x→| 0.33 pt, math-accents: a bar
            // over a 6.96 pt wide, docx/local/mth-d-close); not at the end of an n-ary's operand (closes).
            // A space after the letter takes it too (docx/local/msp-a, msp2-a: "a b" and "x ,y" 0.21 and 0.36 pt), not one of normal text.
            if (atoms[i].Right == AtomClass.Ord && atoms[i].Item is GlyphItem { Italic: > 0 } letter && !IsSpace(atoms[i])
                && (i + 1 == atoms.Count ? closes : atoms[i].Closes || atoms[i].Sign || atoms[i + 1].Sign || atoms[i + 1].Class != AtomClass.Ord
                    || atoms[i + 1].Item is not GlyphItem))
                x += letter.Italic;
        }
        row.Width = x;
        // The last letter's correction is in the width already where the row closes a box.
        row.Italic = atoms.Count > 0 && !(closes && atoms[^1].Right == AtomClass.Ord && atoms[^1].Item is GlyphItem { Italic: > 0 }) ? atoms[^1].Item.Italic : 0;
        return row;

        // The spacing of the classes of the atoms around typed spaces stays beside them, after the left one where it
        // is not ordinary, else before the right one (measured with docx/local/mrs-*, mrt-a at 11 pt: "x= y", "x =y",
        // "x = y", "x+ y", "x ⋅ y", "x → y", "x ≤ y" and "x; y" a thick, medium or thin space more than the spaces;
        // "x (y)", "( x)" none; LibreOffice's extras-ooxmlexport/2120112713: "= " before "{"), but for a comma's spaces
        // (see above) and in Word a full stop's and a colon's ("x: y" without the colon's thin space).
        double Across(int i)
        {
            var entering = IsSpace(atoms[i]);
            var left = i - 1;
            while (left >= 0 && IsSpace(atoms[left]))
                left--;
            var right = i;
            while (right < atoms.Count && IsSpace(atoms[right]))
                right++;
            if (left < 0 || right >= atoms.Count || atoms[left] is { Right: AtomClass.Punct, Item: GlyphItem { Text: "," or ":" or "." } mark } && (Word || mark.Text == ",")
                || (atoms[left].Right != AtomClass.Ord) != entering)
                return 0;
            return Math.Max(Spacing(atoms[left].Right, atoms[right].Class, env), atoms[left].FunctionName ? 3 : 0) * em / 18;
        }
    }

    /// <summary>The atoms of a row made ready to be set side by side: the spaces after commas, colons that are ratios, signs that are no operators.</summary>
    void Ready(List<Atom> atoms, double em)
    {
        Points(atoms);
        // After a comma Word drops a single space, sets two as a space of two ems and keeps three or more as they are
        // (measured with docx/local/msp2-a at 11 pt: "x, y" as "x,y", the comma's thin space after it; "x,  y" 21.98
        // and "x,  +y" 22.10 pt from the comma's end to what follows; "x,   y" three spaces of their own width;
        // semicolons and colons keep their spaces; LibreOffice's extras-ooxmlexport/math-mso2k7). After a full stop it
        // drops a single one too and keeps two or more; PowerPoint drops the first of any number, and sets the first
        // two of any number after a comma as two ems. Normal text keeps its spaces.
        for (var i = 0; i < atoms.Count - 1; i++)
        {
            if (!atoms[i].Sign || atoms[i].Item is not GlyphItem { Text: "," or "." } mark || mark.Text == "." && atoms[i].Right != AtomClass.Punct)
                continue;
            var spaces = 0;
            while (i + 1 + spaces < atoms.Count && IsSpace(atoms[i + 1 + spaces]))
                spaces++;
            if (spaces == 1 || spaces > 1 && mark.Text == "." && !Word)
                atoms.RemoveAt(i + 1);
            else if ((spaces == 2 || spaces > 2 && !Word) && mark.Text == "," && atoms[i + 1].Item is GlyphItem space)
            {
                atoms.RemoveRange(i + 1, 2);
                atoms.Insert(i + 1, atoms[i] with
                {
                    Item = new GlyphItem { Font = space.Font, Glyph = space.Glyph, Size = space.Size, Color = space.Color, Text = space.Text, Width = 2 * em },
                    Class = AtomClass.Ord, Right = AtomClass.Ord,
                });
            }
        }
        // A colon after a typed space is the ratio, a relation, in the space's place (measured with docx/local/mrt-a,
        // mru-a: "x :y" and "x : y" print U+2236 a thick space after x, "x: y" a colon and its space).
        for (var i = 1; i < atoms.Count; i++)
        {
            if (atoms[i] is { Class: AtomClass.Punct, Item: GlyphItem { Text: ":" } colon } && IsSpace(atoms[i - 1]))
            {
                atoms[i] = new Atom(Glyph(0x2236, colon.Size, colon.Color, ":", colon.Character?.Level ?? 0), AtomClass.Rel);
                atoms.RemoveAt(--i);
            }
        }
        // A point, comma or colon that ends a row stands right behind another sign of punctuation in Word ("a.." and "a:,").
        if (Word && atoms.Count > 1 && atoms[^1].Item is GlyphItem { Text: "." or "," or ":" } && atoms[^2] is { Sign: true, Right: AtomClass.Punct })
            atoms[^2] = atoms[^2] with { Right = AtomClass.Slash };
        // "For all", "there is" and "not" stand right before a relation ("∀∈x").
        for (var i = 0; i + 1 < atoms.Count; i++)
        {
            if (atoms[i + 1].Class == AtomClass.Rel && atoms[i] is { Sign: true, Item: GlyphItem { Text: "∀" or "∃" or "∄" or "¬" } })
                atoms[i] = atoms[i] with { Right = AtomClass.Slash };
        }
        // Plus, minus and the signs of both are a sign's own after another operator, a relation, an opening bracket, punctuation or a
        // slash and at the start, and before a closing bracket or punctuation; at the end of a row they stay operators, and the other
        // operators always do ("×b" has a medium space after it). Before a relation Word leaves no room on either side of them,
        // PowerPoint the operator's before; and where another operator follows, PowerPoint keeps them operators ("−−x": the first
        // has room after it, the second none; in Word it is the other way round).
        for (var i = 0; i < atoms.Count; i++)
        {
            if (atoms[i].Class != AtomClass.Bin || atoms[i].Item is GlyphItem and not { Text: "+" or "\u2212" or "±" or "\u2213" })
                continue;
            // Spaces before an operator do not count: after a comma and spaces it is unary too (msp2-a: "x,  +y").
            var k = i - 1;
            while (k >= 0 && IsSpace(atoms[k]))
                k--;
            var before = k < 0 ? AtomClass.Open : atoms[k].Right;
            var after = i + 1 < atoms.Count ? atoms[i + 1].Class : AtomClass.Ord;
            var bare = before is AtomClass.Bin or AtomClass.Op or AtomClass.Rel or AtomClass.Open or AtomClass.Punct or AtomClass.Slash;
            if (after == AtomClass.Rel && (Word || bare))
                atoms[i] = atoms[i] with { Class = AtomClass.Ord, Right = AtomClass.Slash };
            else if (after is AtomClass.Close or AtomClass.Punct or AtomClass.Stop || bare && (Word || after != AtomClass.Bin))
                atoms[i] = atoms[i] with { Class = AtomClass.Ord, Right = AtomClass.Ord };
        }
    }

    static bool IsSpace(Atom atom) => atom.Item is GlyphItem { Text: " " or " " };

    /// <summary>
    /// Commas and full stops before a digit, which are part of a number: without room after them (measured with some hundred strings in
    /// both programs). In Word after anything but a letter, a sign that stands like one (′ ° % ∞ ½) or a construct ("3,14", "(.5)", "=,5"),
    /// not after nothing; in PowerPoint a comma between two digits only, and a full stop not after a closing bracket or other punctuation.
    /// </summary>
    void Points(List<Atom> atoms)
    {
        for (var i = 0; i + 1 < atoms.Count; i++)
        {
            if (!atoms[i].Sign || atoms[i].Item is not GlyphItem { Text: "," or "." } mark || !Digit(atoms[i + 1]))
                continue;
            var within = i > 0 && atoms[i - 1].Item is GlyphItem before
                && (mark.Text == "," && !Word ? Digit(atoms[i - 1])
                    : (Digit(atoms[i - 1]) || IsSpace(atoms[i - 1]) || atoms[i - 1].Sign || before.Text is "#" or "&")
                        && (Word || atoms[i - 1].Right is not (AtomClass.Close or AtomClass.Punct)));
            if (within)
                atoms[i] = atoms[i] with { Class = AtomClass.Ord, Right = AtomClass.Ord };
            else if (mark.Text == ".")
                atoms[i] = atoms[i] with { Class = AtomClass.Ord };
        }

        bool Digit(Atom atom) => atom is { Sign: false, Item: GlyphItem { Text: { Length: 1 } text } } && (Word ? char.IsDigit(text[0]) : char.IsAsciiDigit(text[0]));
    }

    /// <summary>
    /// The space between two atoms, in eighteenths of an em: TeX's table with Office's ways (measured in Word and PowerPoint with some hundred
    /// strings at 20 pt, letter by letter in their PDFs): no space between a closing bracket and punctuation; an ellipsis keeps a thin space
    /// to everything but a relation, a slash and, in Word, a full stop; a slash none to anything but a construct, an ellipsis and the d of a
    /// differential; an exclamation mark those of a construct on its right, but none to brackets, punctuation, a slash and another one.
    /// </summary>
    static double Spacing(AtomClass left, AtomClass right, Env env)
    {
        // 0 none, 1 thin, 2 medium, 3 thick; negative: only at display and text level.
        int[,] table =
        {
            //          Ord  Op  Bin  Rel Open Close Punct Inner Dots Slash Bang Stop
            /* Ord   */ { 0,  1,  -2,  -3,  0,   0,    0,   -1,   -1,   0,   0,   0 },
            /* Op    */ { 1,  1,   0,  -3,  0,   0,    0,   -1,   -1,   0,   1,   0 },
            /* Bin   */ { -2, -2,  0,   0, -2,   0,    0,   -2,   -2,   0,  -2,   0 },
            /* Rel   */ { -3, -3,  0,   0, -3,   0,    0,   -3,   -3,   0,  -3,   0 },
            /* Open  */ { 0,  0,   0,   0,  0,   0,    0,    0,    0,   0,   0,   0 },
            /* Close */ { 0,  1,  -2,  -3,  0,   0,    0,   -1,   -1,   0,   0,   0 },
            /* Punct */ { -1, -1,  0,  -1, -1,  -1,   -1,   -1,   -1,   0,  -1,  -1 },
            /* Inner */ { -1, 1,  -2,  -3, -1,   0,   -1,   -1,   -1,  -1,  -1,   0 },
            /* Dots  */ { -1, 1,  -1,  -3, -1,  -1,   -1,   -1,   -1,   0,  -1,   0 },
            /* Slash */ { 0,  2,   0,   0,  0,   0,    0,   -1,   -1,   0,   0,   0 },
            /* Bang  */ { -1, 1,  -2,  -3, -1,   0,    0,   -1,   -1,   0,   0,   0 },
            /* Stop  */ { -1, -1,  0,  -1, -1,  -1,   -1,   -1,   -1,   0,  -1,  -1 },
        };
        var entry = table[(int)left, (int)right];
        if (entry < 0 && env.Level >= Level.Script)
            return 0;
        return Math.Abs(entry) switch { 1 => 3, 2 => 4, 3 => 5, _ => 0 };
    }

    // ------------------------------------------------------------------ runs

    /// <param name="markers">Whether "&amp;" marks an alignment point (in the rows of an equation array).</param>
    /// <param name="construct">The size of the construct the run is in (its control properties'), if known.</param>
    IEnumerable<Atom> Run(XElement run, Env env, bool markers = false, double? construct = null)
    {
        // Text inserted or moved here in a tracked change (w:ins, w:moveTo inside the m:r) is printed with the run's,
        // deleted text (w:del, w:moveFrom) is not (docx/external/powertools/RP/RP014-Inserted-Math-Control-Char:
        // "A = 2πr²" with the 2 inserted).
        var inserted = run.Elements().Where(e => e.Name.LocalName is "ins" or "moveTo").ToList();
        var style = runStyle(run.Element(runProperties) ?? inserted.Select(i => i.Element(runProperties)).FirstOrDefault(p => p != null));
        var size = Sized(style.Size, env);
        var properties = run.Element(M + "rPr");
        var sty = (string?)properties?.Element(M + "sty")?.Attribute(M + "val");
        var scr = (string?)properties?.Element(M + "scr")?.Attribute(M + "val");
        var normal = On((string?)properties?.Element(M + "nor")?.Attribute(M + "val"), properties?.Element(M + "nor") != null);
        var text = string.Concat(run.Elements().SelectMany(e => e.Name == M + "t" ? [e] : inserted.Contains(e) ? e.Elements(M + "t") : []).Select(t => t.Value));
        // A run at a size other than its construct's is set as text: its glyphs keep their plain forms in scripts and
        // limits and have no italic correction (measured with docx/local/sbt-*, sbu-*, sbv-*: runs at 11 pt under a
        // ctrlPr of 12 or 10 pt, or at 12 under 11, in subscripts, superscripts, prescripts, fractions, limits, n-ary
        // limits and radicals; a superscript right after the advance of such a gamma, "=" right after a subscript k;
        // a script at its construct's size takes the ssty forms; LibreOffice's extras-uiwriter/tdf66405).
        var textLike = construct is { } constructSize && Math.Abs(style.Size - constructSize) > 0.01;
        var level = textLike ? 0 : ScriptLevel(env);
        var atoms = new List<Atom>();
        foreach (var rune in text.EnumerateRunes())
        {
            if (markers && rune.Value == '&')
            {
                atoms.Add(new Atom(new SpaceItem(), AtomClass.Ord) { Marker = true });
                continue;
            }
            // The hyphen-minus of math text is the minus sign (measured: Word draws Cambria Math's minus glyph), in Word
            // the dashes too, and the asterisk the operator (in PowerPoint both also in normal text); an
            // ellipsis after plus, minus or a relation stands on the axis (docx/external/libreoffice/extras-ooxmlexport/
            // EquationWithAboveAndBelowCaption, math-mso2k7: "+…" with U+22EF's glyph), in PowerPoint after all operators
            // but the dot and after a slash too.
            var value = rune.Value switch
            {
                '-' when !normal || !Word => 0x2212,
                >= 0x2011 and <= 0x2014 when Word && !normal => 0x2212,
                '*' when !normal || !Word => 0x2217,
                var same => same,
            };
            if (!normal && value == 0x2026 && atoms.Count > 0 && (atoms[^1].Class == AtomClass.Rel || atoms[^1].Item is GlyphItem { Text: "+" or "\u2212" or "±" or "\u2213" }
                || !Word && atoms[^1] is { Class: AtomClass.Bin or AtomClass.Slash, Item: GlyphItem { Text: not "⋅" } }))
                value = 0x22EF;
            // The letters of differentials, of e and of the imaginary units are shown as italic ones (in PowerPoint always, in Word in the run's style).
            var differential = !normal && value is >= 0x2145 and <= 0x2149;
            var cp = normal ? value : Styled(differential ? "Ddeij"[value - 0x2145] : value, differential && !Word ? null : sty, scr);
            // A styled form the math font lacks falls back to the character itself.
            if (cp != value && font.GlyphFor(cp) == 0)
                cp = value;
            // Normal text (m:nor) is set in the run's text font where it has the character (docx/external/
            // libreoffice/extras-ooxmlimport/tdf170171: "+" in Arial between Cambria Math's "0;" and "∞").
            // PowerPoint sets the letters of scripts as wide and high as at the very size of their level, and draws them at half points (measured with four
            // letters up and down at ten sizes of 54 to 90 pt, and with the baselines of lines with a letter up, down and over a sum).
            var exact = style.Size * Scale(env);
            var glyph = normal && style.Font is { } textFont && textFont != font && textFont.GlyphFor(value) is var plain and not 0
                ? TextGlyph(textFont, plain, value, size, style.Color, level, exact)
                : Glyph(cp, size, style.Color, char.ConvertFromUtf32(value), level, exact);
            if (textLike)
                glyph.Italic = 0;
            var cls = normal ? AtomClass.Ord : ClassOf(value);
            // A differential's d has a thin space before it, as a large operator has, and none after it.
            atoms.Add(new Atom(glyph, cls)
            {
                Right = cls == AtomClass.Op ? AtomClass.Ord : cls == AtomClass.Stop ? AtomClass.Punct : cls,
                Sign = !normal && (cls != AtomClass.Ord || Within(Signs, value)),
            });
        }
        return atoms;
    }

    /// <summary>A glyph of a character, in its script-style form at script levels (1 and 2).</summary>
    /// <param name="exact">The size its box is taken at in PowerPoint; by default its own.</param>
    GlyphItem Glyph(int codepoint, double size, RgbColor color, string? text = null, int level = 0, double? exact = null)
    {
        var id = table.ScriptStyle(font.GlyphFor(codepoint), level);
        var item = GlyphOf(id, size, color, text ?? char.ConvertFromUtf32(codepoint));
        var at = Word ? size : exact ?? size;
        return new GlyphItem
        {
            Font = item.Font, Glyph = item.Glyph, Size = item.Size, Color = item.Color, Text = item.Text, Character = (codepoint, level),
            Width = Set(U(font.GlyphAdvance(id), at)), Ascent = item.Ascent * at / size, Descent = item.Descent * at / size, Italic = item.Italic * at / size,
        };
    }

    /// <summary>
    /// The class a radical or a box has for what follows it: in PowerPoint that of its content's last atom where that is a construct or punctuation
    /// (measured at ten sizes: a thin space behind a radical over a fraction or "a," and a box around a fraction, none behind those around letters).
    /// </summary>
    AtomClass Ending(XElement element, Env env, double size) =>
        !Word && Child(element, "e").LastOrDefault(e => e.Name != M + "ctrlPr") is { } last && Atoms(last, env, size).LastOrDefault() is { Right: AtomClass.Inner or AtomClass.Punct } atom
            ? atom.Right : AtomClass.Ord;

    static int ScriptLevel(Env env) => env.Level switch { Level.Script => 1, Level.ScriptScript => 2, _ => 0 };

    /// <summary>
    /// How wide a glyph is set: PowerPoint rounds each to an eighth of a point, its master unit, as in text (measured: signs of 32 to 48 pixels an em 0.02 to
    /// 0.15 pixels beside their exact places, as the eighths add up, the room between them unrounded; the bars over and under letters begin and end so).
    /// </summary>
    double Set(double width) => Word ? width : Math.Floor(width * 8 + 0.5) / 8;

    /// <summary>A glyph of a text font, without italic correction.</summary>
    GlyphItem TextGlyph(FontData textFont, uint id, int codepoint, double size, RgbColor color, int level, double exact)
    {
        var (_, bottom, _, top) = textFont.GlyphBox(id);
        var em = (Word ? size : exact) / textFont.UnitsPerEm;
        return new GlyphItem
        {
            Font = textFont, Glyph = id, Size = size, Color = color, Text = char.ConvertFromUtf32(codepoint), Character = (codepoint, level),
            Width = Set(textFont.GlyphAdvance(id) * em), Ascent = top * em, Descent = -bottom * em,
        };
    }

    GlyphItem GlyphOf(uint id, double size, RgbColor color, string? text = null, (int CodePoint, int Level)? character = null, bool stretched = false)
    {
        var (_, bottom, _, top) = font.GlyphBox(id);
        return new GlyphItem
        {
            Font = font, Glyph = id, Size = size, Color = color, Text = text, Character = character, Stretched = stretched,
            Width = Set(U(font.GlyphAdvance(id), size)), Ascent = U(top, size), Descent = U(-bottom, size), Italic = U(table.ItalicsCorrection(id), size),
        };
    }

    /// <summary>
    /// A character in its math style: Latin and Greek letters italic by default (m:sty i), upright with p, bold with
    /// b, bold italic with bi; digits only change for bold. m:scr picks the script, fraktur, double-struck,
    /// sans-serif or monospace letters (and digits) of the Mathematical Alphanumeric Symbols, the letters Unicode
    /// keeps elsewhere included (measured: PowerPoint saves these runs as such characters). Characters already in
    /// that block stay.
    /// </summary>
    static int Styled(int cp, string? sty, string? scr = null)
    {
        sty ??= "i";
        var bold = sty is "b" or "bi";
        var italic = sty is "i" or "bi";
        var latin = cp is >= 'A' and <= 'Z' or >= 'a' and <= 'z';
        var capital = cp is >= 'A' and <= 'Z';
        int Latin(int capitals, int smalls) => capital ? capitals + cp - 'A' : smalls + cp - 'a';
        switch (scr)
        {
            case "script" when latin:
                if (!bold && LetterlikeScript.TryGetValue(cp, out var script))
                    return script;
                return bold ? Latin(0x1D4D0, 0x1D4EA) : Latin(0x1D49C, 0x1D4B6);
            case "fraktur" when latin:
                if (!bold && LetterlikeFraktur.TryGetValue(cp, out var fraktur))
                    return fraktur;
                return bold ? Latin(0x1D56C, 0x1D586) : Latin(0x1D504, 0x1D51E);
            case "double-struck" when latin:
                return LetterlikeDoubleStruck.TryGetValue(cp, out var doubled) ? doubled : Latin(0x1D538, 0x1D552);
            case "double-struck" when cp is >= '0' and <= '9':
                return 0x1D7D8 + cp - '0';
            case "sans-serif" when latin:
                return (bold, italic) switch
                {
                    (true, true) => Latin(0x1D63C, 0x1D656),
                    (true, false) => Latin(0x1D5D4, 0x1D5EE),
                    (false, true) => Latin(0x1D608, 0x1D622),
                    _ => Latin(0x1D5A0, 0x1D5BA),
                };
            case "sans-serif" when cp is >= '0' and <= '9':
                return (bold ? 0x1D7EC : 0x1D7E2) + cp - '0';
            case "monospace" when latin:
                return Latin(0x1D670, 0x1D68A);
            case "monospace" when cp is >= '0' and <= '9':
                return 0x1D7F6 + cp - '0';
        }
        if (sty == "p")
            return cp;
        if (latin)
        {
            return (bold, italic) switch
            {
                (true, false) => Latin(0x1D400, 0x1D41A),
                (true, true) => Latin(0x1D468, 0x1D482),
                _ => cp == 'h' ? 0x210E : Latin(0x1D434, 0x1D44E),
            };
        }
        // Greek: α to ω and the capitals Α to Ω (the reserved U+03A2 falls on ϴ in the math alphabets), capitals
        // italic too (measured: PowerPoint saves a plain Γ as 𝛤).
        if (cp is >= 0x03B1 and <= 0x03C9)
            return (bold, italic) switch { (true, true) => 0x1D736, (true, false) => 0x1D6C2, _ => 0x1D6FC } + cp - 0x03B1;
        if (cp is >= 0x0391 and <= 0x03A9)
            return (bold, italic) switch { (true, true) => 0x1D71C, (true, false) => 0x1D6A8, _ => 0x1D6E2 } + cp - 0x0391;
        // The nabla after the capitals, the partial differential and the symbol variants ϵ ϑ ϰ ϕ ϱ ϖ after the small
        // letters (measured: Word draws ∇ and ∂ as 𝛻 and 𝜕).
        var after = cp switch { 0x2207 => -1, 0x2202 => 0, 0x03F5 => 1, 0x03D1 => 2, 0x03F0 => 3, 0x03D5 => 4, 0x03F1 => 5, 0x03D6 => 6, _ => (int?)null };
        if (after is { } k)
            return (bold, italic) switch { (true, true) => 0x1D74F, (true, false) => 0x1D6DB, _ => 0x1D715 } + (k < 0 ? -0x1A : k);
        if (cp is >= '0' and <= '9' && bold)
            return 0x1D7CE + cp - '0';
        return cp;
    }

    // Letters of the math alphabets that Unicode encodes in the Letterlike Symbols block instead.
    static readonly Dictionary<int, int> LetterlikeScript = new()
    {
        ['B'] = 0x212C, ['E'] = 0x2130, ['F'] = 0x2131, ['H'] = 0x210B, ['I'] = 0x2110, ['L'] = 0x2112, ['M'] = 0x2133, ['R'] = 0x211B,
        ['e'] = 0x212F, ['g'] = 0x210A, ['o'] = 0x2134,
    };

    static readonly Dictionary<int, int> LetterlikeFraktur = new()
    {
        ['C'] = 0x212D, ['H'] = 0x210C, ['I'] = 0x2111, ['R'] = 0x211C, ['Z'] = 0x2128,
    };

    static readonly Dictionary<int, int> LetterlikeDoubleStruck = new()
    {
        ['C'] = 0x2102, ['H'] = 0x210D, ['N'] = 0x2115, ['P'] = 0x2119, ['Q'] = 0x211A, ['R'] = 0x211D, ['Z'] = 0x2124,
    };

    /// <summary>
    /// The relations and the binary operators among the 1,450 signs of Cambria Math, as Word spaces them between two letters
    /// (measured in display equations of 20 pt: 5/18 em on both sides of a relation, 4/18 em of an operator); first and last of
    /// every run of them, signs the font lacks left out.
    /// </summary>
    static readonly (int First, int Last)[] Relations =
    [
        (0x3C, 0x3E), (0x2020, 0x2021), (0x2190, 0x21B3), (0x21B6, 0x21B7), (0x21BA, 0x21E9), (0x21F4, 0x21FF), (0x2208, 0x220D), (0x221D, 0x221D),
        (0x2223, 0x2226), (0x2234, 0x2237), (0x2239, 0x2239), (0x223B, 0x223E), (0x2241, 0x228B), (0x228F, 0x2292), (0x22A2, 0x22A3), (0x22A5, 0x22B9),
        (0x22C8, 0x22C8), (0x22CD, 0x22CD), (0x22D0, 0x22D1), (0x22D4, 0x22EE), (0x22F0, 0x22FF), (0x2322, 0x2323), (0x233F, 0x233F), (0x23B0, 0x23B1),
        (0x27D2, 0x27D4), (0x27DA, 0x27DF), (0x27F0, 0x297F), (0x29CE, 0x29D5), (0x29DF, 0x29DF), (0x29E1, 0x29E1), (0x29E3, 0x29E6), (0x29F4, 0x29F4),
        (0x2A59, 0x2A59), (0x2A66, 0x2A70), (0x2A73, 0x2AE0), (0x2AE2, 0x2AF0), (0x2AF2, 0x2AF3), (0x2AF7, 0x2AFA),
    ];

    /// <summary>The binary operators, see <see cref="Relations"/>.</summary>
    static readonly (int First, int Last)[] Operators =
    [
        ('*', '+'), ('-', '-'), (0xB1, 0xB1), (0xB7, 0xB7), (0xD7, 0xD7), (0xF7, 0xF7), (0x2022, 0x2022), (0x2044, 0x2044), (0x2212, 0x2219),
        (0x2227, 0x222A), (0x2238, 0x2238), (0x223A, 0x223A), (0x2240, 0x2240), (0x228C, 0x228E), (0x2293, 0x22A1), (0x22BA, 0x22BD), (0x22C4, 0x22C7),
        (0x22C9, 0x22CC), (0x22CE, 0x22CF), (0x22D2, 0x22D3), (0x2305, 0x2306), (0x233D, 0x233D), (0x25B2, 0x25B9), (0x25BC, 0x25C5), (0x25CA, 0x25CB),
        (0x25E6, 0x25E6), (0x25EB, 0x25EC), (0x25F8, 0x25FF), (0x27D1, 0x27D1), (0x27E0, 0x27E5), (0x29B6, 0x29B9), (0x29C0, 0x29C1), (0x29C4, 0x29C8),
        (0x29D6, 0x29D7), (0x29E2, 0x29E2), (0x29EB, 0x29EB), (0x29F5, 0x29F7), (0x29FA, 0x29FB), (0x29FE, 0x29FF), (0x2A22, 0x2A58), (0x2A5A, 0x2A65),
        (0x2A71, 0x2A72), (0x2AF4, 0x2AF6), (0x2AFB, 0x2AFB), (0x2AFD, 0x2AFE),
    ];

    static bool Within((int First, int Last)[] ranges, int cp)
    {
        var (low, high) = (0, ranges.Length - 1);
        while (low <= high)
        {
            var middle = (low + high) / 2;
            if (cp < ranges[middle].First)
                high = middle - 1;
            else if (cp > ranges[middle].Last)
                low = middle + 1;
            else
                return true;
        }
        return false;
    }

    /// <summary>The signs that space like letters but do not stand like them: an italic letter before one keeps its correction (measured like <see cref="Relations"/>).</summary>
    static readonly (int First, int Last)[] Signs =
    [
        (' ', ' '), ('^', '_'), ('|', '|'), ('~', '~'), (0xAC, 0xAC), (0x2016, 0x2016), (0x2140, 0x2140), (0x2145, 0x2149), (0x2200, 0x2201), (0x2203, 0x2204),
        (0x2206, 0x2206), (0x220F, 0x2211), (0x222B, 0x2233), (0x22C0, 0x22C3), (0x27D5, 0x27D9), (0x2980, 0x2980), (0x2982, 0x2982), (0x2999, 0x299A),
        (0x29F8, 0x29F9), (0x2A00, 0x2A21), (0x2AFC, 0x2AFC), (0x2AFF, 0x2AFF),
    ];

    AtomClass ClassOf(int cp) => cp switch
    {
        // PowerPoint leaves no room around a multiplication sign and treats it like a slash in all else (measured: "x×−y" with the
        // minus right between them, "a×ⅆx" a medium space before the d); its backslash is a letter's like, and its dashes are punctuation.
        '/' => AtomClass.Slash,
        '\\' => Word ? AtomClass.Slash : AtomClass.Ord,
        0xD7 when !Word => AtomClass.Slash,
        0x2013 or 0x2014 => AtomClass.Punct,
        _ when Within(Operators, cp) => AtomClass.Bin,
        _ when Within(Relations, cp) => AtomClass.Rel,
        0x2026 or 0x22EF => AtomClass.Dots,
        0x2145 or 0x2146 => AtomClass.Op,
        '!' => AtomClass.Bang,
        // A colon is punctuation (measured with docx/local/mrt-a, mru-a: "x:y", "a:=b", "f:A→B", "x:(y)" no space before
        // it, a thin space after it; see Row for a colon after a space), and so are the question mark and its like.
        '.' => Word ? AtomClass.Stop : AtomClass.Punct,
        ',' or ';' or ':' or '?' or 0xA1 or 0xBF or 0x2010 or 0x203C => AtomClass.Punct,
        // Typed roots take what follows like an opening bracket: a sign after them is unary.
        '(' or '[' or '{' or 0x221A or 0x221B or 0x221C => AtomClass.Open,
        ')' or ']' or '}' => AtomClass.Close,
        >= 0x2308 and <= 0x230B or >= 0x231C and <= 0x231F or >= 0x27E6 and <= 0x27EF or >= 0x29D8 and <= 0x29DB or 0x29FC or 0x29FD => cp % 2 == 0 ? AtomClass.Open : AtomClass.Close,
        0x2329 or 0x232A or >= 0x2983 and <= 0x2998 => cp % 2 == 1 ? AtomClass.Open : AtomClass.Close,
        _ => AtomClass.Ord,
    };

    // ------------------------------------------------------------------ fractions

    MathItem Fraction(XElement f, Env env, double baseSize)
    {
        var type = Property(f, "fPr", "type") ?? "bar";
        var color = runStyle(f.Element(M + "fPr")?.Element(M + "ctrlPr")?.Element(runProperties)).Color;
        var size = Sized(baseSize, env);
        if (type == "lin")
        {
            // Linear: numerator, slash, denominator on the line.
            var atoms = new List<Atom>
            {
                new(Sequence(Child(f, "num"), env, baseSize), AtomClass.Ord),
                new(Glyph('/', size, color), AtomClass.Ord),
                new(Sequence(Child(f, "den"), env, baseSize), AtomClass.Ord),
            };
            return Row(atoms, env, baseSize);
        }
        var num = Argument(f, "num", env.Num, baseSize);
        var den = Argument(f, "den", env.Den, baseSize);
        if (type == "skw")
            return Skewed(num, den, size, color);
        var display = env.Level == Level.Display;
        var axis = U(table.AxisHeight, size);
        var thickness = type == "noBar" ? 0 : U(table.FractionRuleThickness, size);
        var numShift = U(display ? table.FractionNumeratorDisplayStyleShiftUp : table.FractionNumeratorShiftUp, size);
        var denShift = U(display ? table.FractionDenominatorDisplayStyleShiftDown : table.FractionDenominatorShiftDown, size);
        double up, down;
        if (type == "noBar")
        {
            var gap = U(display ? table.StackDisplayStyleGapMin : table.StackGapMin, size);
            up = U(display ? table.StackTopDisplayStyleShiftUp : table.StackTopShiftUp, size);
            down = U(display ? table.StackBottomDisplayStyleShiftDown : table.StackBottomShiftDown, size);
            var missing = gap - ((up - num.Descent) - (den.Ascent - down));
            if (missing > 0)
            {
                up += missing / 2;
                down += missing / 2;
            }
        }
        else
        {
            var numGap = U(display ? table.FractionNumDisplayStyleGapMin : table.FractionNumeratorGapMin, size);
            var denGap = U(display ? table.FractionDenomDisplayStyleGapMin : table.FractionDenominatorGapMin, size);
            up = Math.Max(numShift, num.Descent + numGap + axis + thickness / 2);
            down = Math.Max(denShift, den.Ascent + denGap - axis + thickness / 2);
        }
        // PowerPoint leaves 0.05 em on both sides of a fraction that is another's numerator or denominator, and the bar of one as wide as such a
        // fraction begins as much as that is wider further left (measured with fractions in numerators, in denominators and in those of them, and beside
        // a wider numerator, at ten sizes of 36 to 66 pt).
        double Beside(string part) => !Word && f.Element(M + part) is { } outer && outer.Elements().Where(e => e.Name != M + "ctrlPr" && e.Name != M + "argPr").ToList() is [var only]
            && only.Name == M + "f" ? 0.05 * size : 0;
        var (besideNum, besideDen) = (Beside("num"), Beside("den"));
        var width = Math.Max(num.Width + 2 * besideNum, den.Width + 2 * besideDen);
        var result = new ListItem();
        result.Add(num, (width - num.Width) / 2, -up);
        result.Add(den, (width - den.Width) / 2, down);
        if (thickness > 0)
        {
            var further = 2 * (num.Width + 2 * besideNum >= width ? besideNum : besideDen);
            result.Add(new RuleItem { Color = color, Width = width + further, Ascent = axis + thickness / 2, Descent = -(axis - thickness / 2) }, -further, 0);
        }
        result.Width = width;
        return result;
    }

    /// <summary>
    /// A skewed fraction (measured: Office's): the numerator's ink ending SkewedFractionVerticalGap / 2 above the
    /// math axis and the denominator's starting as far below it, SkewedFractionHorizontalGap between them, and
    /// between those a fraction slash (U+2044) in the largest size not taller than their joint ink, centered on it.
    /// </summary>
    MathItem Skewed(MathItem num, MathItem den, double size, RgbColor color)
    {
        var axis = U(table.AxisHeight, size);
        var gap = U(table.SkewedFractionVerticalGap, size);
        var across = U(table.SkewedFractionHorizontalGap, size);
        var numY = -(axis + gap / 2 + num.Descent);
        var denY = den.Ascent - axis + gap / 2;
        var top = numY - num.Ascent;
        var bottom = denY + den.Descent;
        var slash = Stretched(0x2044, bottom - top, size, color, vertically: true, fit: true);
        var (inkLeft, inkRight) = (0.0, slash.Width);
        if (slash is GlyphItem glyph)
        {
            var (left, _, right, _) = font.GlyphBox(glyph.Glyph);
            (inkLeft, inkRight) = (U(left, size), U(right, size));
        }
        var result = new ListItem();
        result.Add(num, 0, numY);
        result.Add(den, num.Width + across, denY);
        result.Add(slash, num.Width + across / 2 - (inkLeft + inkRight) / 2, (top + bottom) / 2 - (slash.Descent - slash.Ascent) / 2);
        result.Width = num.Width + across + den.Width;
        return result;
    }

    // ------------------------------------------------------------------ scripts

    Atom Scripts(XElement element, Env env, double baseSize)
    {
        // An empty base takes the scripts as a letter would (mph-24-sup: "2" 0.36 em up).
        var empty = element.Element(M + "e") is { } scriptBase && !HasContent(scriptBase);
        var baseAtoms = empty
            ? [new Atom(Placeholder(env, baseSize), AtomClass.Ord)]
            : Child(element, "e").SelectMany(e => Atoms(e, env, baseSize)).ToList();
        var nucleus = baseAtoms.Count == 1 ? baseAtoms[0].Item : Row(baseAtoms, env, baseSize);
        var cls = baseAtoms.Count == 1 ? baseAtoms[0].Class : AtomClass.Ord;
        var right = baseAtoms.Count == 1 ? baseAtoms[0].Right : AtomClass.Ord;
        var sup = element.Name.LocalName is "sSup" or "sSubSup" ? Argument(element, "sup", env.Sup, baseSize) : null;
        var sub = element.Name.LocalName is "sSub" or "sSubSup" ? Argument(element, "sub", env.Sub, baseSize) : null;
        var boxed = Boxed(nucleus, env, baseSize);
        // A scripted delimiter still opens on its left and closes on its right.
        return new Atom(Attach(nucleus, sup, sub, env, baseSize, !boxed && (nucleus is GlyphItem || empty || Stacked(element.Element(M + "e"))), boxed), cls)
        {
            Right = right,
        };
    }

    /// <summary>
    /// Whether a base is a single glyph at a size other than its construct's (the control properties'): its scripts
    /// sit by its height and depth as by a box's, however far it reaches (measured with docx/local/sbu-*, sbv-*: gamma
    /// at 11 pt under a ctrlPr of 12 pt its subscript 4.08 pt down, its depth 2.16 and SubscriptBaselineDropMin at 12 pt,
    /// at 12 pt under 11 pt 4.08, at 11 pt under 10 pt 3.74; at the construct's size 2.42 and 2.30 down by
    /// SubscriptShiftDown; LibreOffice's extras-uiwriter/tdf66405).
    /// </summary>
    bool Boxed(MathItem nucleus, Env env, double baseSize) =>
        (nucleus is ListItem { Children: [(var only, _, _)] } ? only : nucleus) is GlyphItem glyph && Math.Abs(glyph.Size - Sized(baseSize, env)) > 0.01;

    /// <summary>
    /// Whether a base is a single character under or over limits (limUpp, limLow) or after prescripts (sPre), however
    /// nested: scripts after it sit as after that character, not by the stack's height (measured with
    /// docx/local/mls-*, mlt-*: x with 6 above, 3 below, a over b above or below, or both, and with prescripts, its
    /// scripts 4.56 pt up and 2.64 down as on x alone in Cambria Math 12, inline and displayed; x over y with 6 above
    /// takes its scripts by the stack's height; LibreOffice's extras-ooxmlexport/math-subscripts).
    /// </summary>
    static bool Stacked(XElement? argument)
    {
        static List<XElement> Parts(XElement? e) =>
            e?.Elements().Where(c => c.Name.Namespace == M && c.Name.LocalName is not ("argPr" or "ctrlPr")).ToList() ?? [];
        static bool Character(XElement? e) => Parts(e) is [{ } run] && run.Name == M + "r"
            && string.Concat(run.Elements(M + "t").Select(t => t.Value)) is { Length: > 0 } text
            && (text.Length == 1 || text.Length == 2 && char.IsSurrogatePair(text[0], text[1]));
        return Parts(argument) is [{ } only] && only.Name.LocalName is "limUpp" or "limLow" or "sPre"
            && (Character(only.Element(M + "e")) || Stacked(only.Element(M + "e")));
    }

    /// <summary>
    /// Scripts after a nucleus (OpenType MATH rules): the superscript at least SuperscriptShiftUp (cramped:
    /// …ShiftUpCramped) above the baseline, its bottom at least SuperscriptBottomMin, the subscript at least
    /// SubscriptShiftDown below, its top at most SubscriptTopMax; for a nucleus that is not a single glyph and
    /// reaches above the font's ascent (below its descent) also relative to its top (bottom; measured: Office
    /// scripts "(a+b)" with ordinary parentheses and an accented letter like a letter, a fraction and tall
    /// parentheses by their height); the two at least SubSuperscriptGapMin apart; the superscript after the
    /// nucleus's italic correction, SpaceAfterScript after both. A boxed nucleus (see Boxed) counts by its top and
    /// bottom however far it reaches.
    /// </summary>
    MathItem Attach(MathItem nucleus, MathItem? sup, MathItem? sub, Env env, double baseSize, bool simple, bool boxed = false)
    {
        var size = Sized(baseSize, env);
        double supShift = 0, subShift = 0;
        if (sup != null)
        {
            supShift = U(env.Cramped ? table.SuperscriptShiftUpCramped : table.SuperscriptShiftUp, size);
            supShift = Math.Max(supShift, sup.Descent + U(table.SuperscriptBottomMin, size));
            if (!simple && (boxed || nucleus.Ascent > font.Ascent * size))
                supShift = Math.Max(supShift, nucleus.Ascent - U(table.SuperscriptBaselineDropMax, size));
        }
        if (sub != null)
        {
            subShift = U(table.SubscriptShiftDown, size);
            subShift = Math.Max(subShift, sub.Ascent - U(table.SubscriptTopMax, size));
            if (!simple && (boxed || nucleus.Descent > font.Descent * size))
                subShift = Math.Max(subShift, nucleus.Descent + U(table.SubscriptBaselineDropMin, size));
        }
        if (sup != null && sub != null)
        {
            var gap = (supShift - sup.Descent) - (sub.Ascent - subShift);
            var minimum = U(table.SubSuperscriptGapMin, size);
            if (gap < minimum)
            {
                subShift += minimum - gap;
                var maxBottom = U(table.SuperscriptBottomMaxWithSubscript, size);
                var lift = maxBottom - (supShift - sup.Descent);
                if (lift > 0)
                {
                    supShift += lift;
                    subShift -= lift;
                }
            }
        }
        var result = new ListItem();
        result.Add(nucleus, 0, 0);
        var after = U(table.SpaceAfterScript, size);
        var end = nucleus.Width;
        if (sup != null)
        {
            // A letter's top right math kern at the superscript's bottom moves it further (measured with
            // docx/local/mth-d-sup, msk-*: x^2, r^2 and A^2 54, 53 and -44 units right of the italic correction in
            // Cambria Math 11, its kerns 50, 55 and -40 at that height; e, f and k 13 to 22 units more than theirs).
            // The superscript's own bottom left kern at the letter's top adds to it (measured with
            // docx/external/libreoffice/extras-ooxmlexport/math-subscripts: e^x 0.24 pt further than e's kern, x's 65
            // units at 8.5 pt; msk-*: digits have none).
            var kern = 0.0;
            if (!boxed && nucleus is GlyphItem glyph && glyph.Font == font)
            {
                kern = U(table.Kern(glyph.Glyph, 0, (int)Math.Round((supShift - sup.Descent) * font.UnitsPerEm / glyph.Size)), glyph.Size);
                if (FirstGlyph(sup) is { } first && first.Font == font)
                    kern += U(table.Kern(first.Glyph, 3, (int)Math.Round((nucleus.Ascent - supShift) * font.UnitsPerEm / first.Size)), first.Size);
            }
            result.Add(sup, nucleus.Width + nucleus.Italic + kern, -supShift);
            end = Math.Max(end, nucleus.Width + nucleus.Italic + kern + sup.Width);
        }
        if (sub != null)
        {
            // A letter's bottom right math kern at the subscript's top moves it (measured with docx/local/sbu-c11,
            // sbu-noc, sbt-12, sbv-ss-same: the subscript of gamma 0.41 pt left in Cambria Math 11, its kern -68 units
            // at that height).
            var kern = 0.0;
            if (!boxed && nucleus is GlyphItem glyph && glyph.Font == font)
            {
                kern = U(table.Kern(glyph.Glyph, 2, (int)Math.Round((sub.Ascent - subShift) * font.UnitsPerEm / glyph.Size)), glyph.Size);
                if (FirstGlyph(sub) is { } first && first.Font == font)
                    kern += U(table.Kern(first.Glyph, 1, (int)Math.Round((subShift - nucleus.Descent) * font.UnitsPerEm / first.Size)), first.Size);
            }
            result.Add(sub, nucleus.Width + kern, subShift);
            end = Math.Max(end, nucleus.Width + kern + sub.Width);
        }
        result.Width = end + after;
        return result;
    }

    /// <summary>The glyph a script begins with, also first in its row (at its start, on its baseline), or null.</summary>
    static GlyphItem? FirstGlyph(MathItem item) => item switch
    {
        GlyphItem glyph => glyph,
        ListItem { Children: [(var first, 0, 0), ..] } => FirstGlyph(first),
        _ => null,
    };

    MathItem PreScripts(XElement element, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        var nucleus = Sequence(Child(element, "e"), env, baseSize);
        var sup = Argument(element, "sup", env.Sup, baseSize);
        var sub = Argument(element, "sub", env.Sub, baseSize);
        var boxed = Boxed(nucleus, env, baseSize);
        var simple = !boxed && (nucleus is GlyphItem || Stacked(element.Element(M + "e")));
        var attached = (ListItem)Attach(new SpaceItem { Ascent = nucleus.Ascent, Descent = nucleus.Descent }, sup, sub, env, baseSize, simple, boxed);
        // Half the space after scripts goes before the prescripts, the nucleus right after them (measured with
        // docx/local/mls-inl, mlt-inl: "5" over "4" 0.44 pt further on than with the space between, x 4.92 pt after them,
        // a digit's advance in Cambria Math 8.52).
        var space = U(table.SpaceAfterScript, size);
        var width = Math.Max(sup.Width, sub.Width);
        var result = new ListItem();
        foreach (var (item, _, y) in attached.Children.Skip(1))
            result.Add(item, space + width - item.Width, y);
        result.Add(nucleus, space + width, 0);
        result.Italic = nucleus.Italic;
        return result;
    }

    // ------------------------------------------------------------------ radicals

    MathItem Radical(XElement rad, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        var color = runStyle(rad.Element(M + "radPr")?.Element(M + "ctrlPr")?.Element(runProperties)).Color;
        var radicand = Base(rad, env.Crampd, baseSize);
        var display = env.Level == Level.Display;
        var gap = U(display ? table.RadicalDisplayStyleVerticalGap : table.RadicalVerticalGap, size);
        var thickness = U(table.RadicalRuleThickness, size);
        var extra = U(table.RadicalExtraAscender, size);
        // Word sizes and places the sign as if the radicand reached at least from the baseline up to
        // FlattenedAccentBaseHeight: the sign's middle a rule thickness above the radicand's so taken, its bar at least
        // the gap above it (measured with docx/local/mre-d48, mre-i48: square roots in Cambria Math 48 pt of x, t, +, i,
        // 4, b, y, j, an infinity and a times sign, displayed and inline, the bars within 3.3 font units of Word's;
        // mrd-disp, mrd-inl: x_2 and a^2 with the larger variant only displayed, (x+1), x/y; LibreOffice's
        // extras-ooxmlexport/math-color-ctrlpr). PowerPoint's for the radicand itself, however low (measured with ten
        // radicands at ten sizes of 54 to 90 pt: a, g, H, Hg, p, "a,", a fraction, scripts and a radical; signs and bars
        // within 0.003 em).
        var (ascent, descent) = Word
            ? (Math.Max(radicand.Ascent, U(table.FlattenedAccentBaseHeight, size)), Math.Max(radicand.Descent, 0))
            : (radicand.Ascent, radicand.Descent);
        var target = ascent + descent + gap + thickness;
        var surd = Stretched(0x221A, target, size, color, vertically: true);
        var height = surd.Ascent + surd.Descent;
        var top = Math.Max((ascent - descent + height) / 2 + thickness, ascent + gap + thickness);
        var result = new ListItem();
        var x = 0.0;
        if (Property(rad, "radPr", "degHide") is not ("on" or "1" or "true") && rad.Element(M + "deg")?.Elements().Any() == true)
        {
            var degree = Sequence(Child(rad, "deg"), env with { Level = Level.ScriptScript }, baseSize);
            var before = U(table.RadicalKernBeforeDegree, size);
            var raise = height * table.RadicalDegreeBottomRaisePercent / 100.0;
            result.Add(degree, before, -(raise - (height - top)) - degree.Descent);
            x = Math.Max(0, before + degree.Width + U(table.RadicalKernAfterDegree, size));
        }
        result.Add(surd, x, -(top - surd.Ascent));
        result.Add(radicand, x + surd.Width, 0);
        result.Add(new RuleItem { Color = color, Width = radicand.Width, Ascent = top, Descent = -(top - thickness), Stretched = true }, x + surd.Width, 0);
        result.Ascent = Math.Max(result.Ascent, top + extra);
        return result;
    }

    // ------------------------------------------------------------------ stretchy glyphs

    /// <summary>
    /// A glyph at least <paramref name="target"/> points tall (or wide): its smallest size variant that is, else
    /// built from its assembly's parts, the extenders repeated and the overlaps spread to reach the size exactly.
    /// With <paramref name="fit"/> the largest variant that is not bigger than the target instead (Office's
    /// delimiters, slashes and accents; measured), the glyph itself when even that is, the assembly only once the
    /// target outgrows all variants.
    /// </summary>
    MathItem Stretched(int codepoint, double target, double size, RgbColor color, bool vertically, bool fit = false)
    {
        var glyph = font.GlyphFor(codepoint);
        var text = char.ConvertFromUtf32(codepoint);
        // The delimiter at its own size stands for its character, which Word's PDF holds as text (LibreOffice's
        // extras-ooxmlexport/math-d: "|" one black column in Word, two gray ones as an outline).
        var basic = GlyphOf(glyph, size, color, text, (codepoint, 0), stretched: true);
        double Extent(MathItem item) => vertically ? item.Ascent + item.Descent : item.Width;
        if (Extent(basic) >= target)
            return basic;
        var variants = table.Variants(glyph, vertically);
        if (fit)
        {
            var parts = table.Assembly(glyph, vertically);
            if (variants.Count == 0 || U(variants[^1].Size, size) < target && parts.Count > 0)
                return parts.Count > 0 ? Assembled(parts, target, size, color, text, vertically) : basic;
            var best = basic;
            foreach (var (variant, advance) in variants)
            {
                if (U(advance, size) > target)
                    break;
                best = GlyphOf(variant, size, color, text, stretched: true);
            }
            return best;
        }
        foreach (var (variant, advance) in variants)
        {
            if (U(advance, size) >= target)
                return GlyphOf(variant, size, color, text, stretched: true);
        }
        var assembly = table.Assembly(glyph, vertically);
        if (assembly.Count == 0)
            return variants.Count > 0 ? GlyphOf(variants[^1].Glyph, size, color, text, stretched: true) : basic;
        return Assembled(assembly, target, size, color, text, vertically);
    }

    /// <summary>A glyph built from its assembly's parts to <paramref name="target"/> points: extenders repeated, overlaps spread.</summary>
    ListItem Assembled(IReadOnlyList<GlyphPart> parts, double target, double size, RgbColor color, string text, bool vertically)
    {
        var minOverlap = table.MinConnectorOverlap;
        // Repeat the extenders until the parts reach the target with the smallest overlap.
        var repeats = 0;
        List<GlyphPart> chosen;
        double reach;
        do
        {
            chosen = parts.SelectMany(p => p.Extender ? Enumerable.Repeat(p, repeats) : [p]).ToList();
            reach = U(chosen.Sum(p => p.FullAdvance) - minOverlap * Math.Max(0, chosen.Count - 1), size);
            repeats++;
        } while (reach < target && repeats < 100);
        // Spread the extra overlap over the joints, as far as the connectors allow.
        var joints = Math.Max(1, chosen.Count - 1);
        var overlap = minOverlap + (reach - target) / joints * font.UnitsPerEm / size;
        var list = new ListItem();
        var position = 0.0;
        var (ascent, descent) = (double.MinValue, double.MinValue);
        for (var i = 0; i < chosen.Count; i++)
        {
            var part = GlyphOf(chosen[i].Glyph, size, color, i == 0 ? text : null, stretched: true);
            if (i > 0)
            {
                var allowed = Math.Min(overlap, Math.Min(chosen[i - 1].EndConnector, chosen[i].StartConnector));
                position -= U((int)Math.Round(Math.Max(minOverlap, allowed)), size);
            }
            // Vertical parts go upwards from the bottom one, each with its bottom where the previous one's advance
            // (less the overlap) ends; the assembly stands on the baseline, callers move it.
            if (vertically)
                list.Add(part, 0, -position - part.Descent);
            else
                list.Add(part, position, 0);
            (ascent, descent) = (Math.Max(ascent, part.Ascent), Math.Max(descent, part.Descent));
            position += U(chosen[i].FullAdvance, size);
        }
        // A horizontal assembly reaches as high and low as its parts' ink (an underbrace lies wholly below the
        // baseline), not down to the baseline as lists do.
        if (!vertically && chosen.Count > 0)
            (list.Ascent, list.Descent) = (ascent, descent);
        return list;
    }

    /// <summary>A stretched glyph centered on the math axis.</summary>
    MathItem OnAxis(MathItem glyph, double size)
    {
        var axis = U(table.AxisHeight, size);
        var shift = (glyph.Ascent - glyph.Descent) / 2 - axis;
        var list = new ListItem();
        list.Add(glyph, 0, shift);
        list.Italic = glyph.Italic;
        return list;
    }

    // ------------------------------------------------------------------ n-ary operators

    /// <summary>
    /// An n-ary operator with its limits and its operand, as one atom; below display style the limits always go
    /// beside the operator, also under m:limLoc undOvr (measured: Office's inline ∑; docx/local/mnx-cases: a sum or
    /// integral in a fraction's numerator or denominator, a skewed fraction, a superscript and a delimiter of two
    /// parts has them beside it, in parentheses, a matrix, a radical, an equation array, a box, under a bar or an
    /// accent and in a linear fraction under and over it).
    /// </summary>
    Atom Nary(XElement nary, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        var color = runStyle(nary.Element(M + "naryPr")?.Element(M + "ctrlPr")?.Element(runProperties)).Color;
        var chr = Property(nary, "naryPr", "chr") is { Length: > 0 } c ? char.ConvertToUtf32(c, 0) : 0x222B;
        var integral = chr is >= 0x222B and <= 0x2233 or >= 0x2A0B and <= 0x2A1C;
        var limLoc = env.Level != Level.Display ? "subSup" : Property(nary, "naryPr", "limLoc") ?? (integral ? IntegralLimits : NaryLimits);
        var display = env.Level == Level.Display;
        var glyph = font.GlyphFor(chr);
        var op = GlyphOf(glyph, size, color, char.ConvertFromUtf32(chr));
        var operand = Base(nary, env, baseSize, closes: false);
        // The display size: the first variant at least 1.5 × DisplayOperatorMinHeight tall (measured: Office's display
        // ∑ and ∫ in Cambria Math are their third sizes, 1.91 and 2.15 em). An operator that grows with its operand
        // (m:grow, not an integral) takes the first variant at least as tall as the operand less a tolerance,
        // displayed or inline (measured with docx/local/mng-*-s-*: sums over x, a fraction, nested fractions and those
        // in parentheses in Cambria Math 12, every size as Word's; mnb-*, mnl-*: binomials in parentheses 1.909 to
        // 1.926 em tall keep 1.91 em, with limits alike; the tolerance lies between 0.016 and 0.143 em, 0.08 taken;
        // LibreOffice's extras-ooxmlexport/tdf133030, EquationAsScientificNumbering, math-bold-italic; integrals
        // grow by a rule not found, mng-*-n-*, and keep their size).
        var minimum = display ? U(table.DisplayOperatorMinHeight, size) * 1.5 : 0;
        if (!integral && nary.Element(M + "naryPr")?.Element(M + "grow") is { } grow && On((string?)grow.Attribute(M + "val"), true))
            minimum = Math.Max(minimum, operand.Ascent + operand.Descent - 0.08 * size);
        if (minimum > 0)
        {
            foreach (var (variant, advance) in table.Variants(glyph, true))
            {
                op = GlyphOf(variant, size, color, char.ConvertFromUtf32(chr));
                if (U(advance, size) >= minimum)
                    break;
            }
        }
        var centered = OnAxis(op, size);
        var italic = op.Italic;
        var hideSub = On(Property(nary, "naryPr", "subHide"), false);
        var hideSup = On(Property(nary, "naryPr", "supHide"), false);
        var sub = hideSub ? null : Argument(nary, "sub", env.Sub, baseSize);
        var sup = hideSup ? null : Argument(nary, "sup", env.Sup, baseSize);
        // The operand follows a thin space after the operator and its limits, less what the display size adds to
        // the operator's italic correction, and at least SpaceAfterScript after limits beside it (measured: display
        // integrals take their operand right at their advance, inline ones and sums a thin space after).
        var gap = 3 * size / 18 - (italic - U(table.ItalicsCorrection(glyph), size));
        var result = new ListItem();
        double operandX;
        if (limLoc == "undOvr")
        {
            var block = UnderOver(centered, sup, sub, size, italic);
            result.Add(block, 0, 0);
            // PowerPoint keeps the whole space behind an integral with its limits under and over it, also where they are hidden, and behind the
            // end of an upper one that reaches beyond it (measured at ten sizes).
            operandX = Word ? block.Width + gap : ((ListItem)block).Children.Max(c => c.X + c.Item.Width) + 3 * size / 18;
            // Hidden limits keep the baselines they would stand on (measured: Office's line over a ∑ without
            // limits is as tall as UpperLimitBaselineRiseMin above it).
            if (hideSup)
                result.Ascent = Math.Max(result.Ascent, centered.Ascent + U(table.UpperLimitBaselineRiseMin, size));
            if (hideSub)
                result.Descent = Math.Max(result.Descent, centered.Descent + U(table.LowerLimitBaselineDropMin, size));
        }
        else
        {
            result.Add(centered, 0, 0);
            // Limits beside the operator go by the script rules, relative to its top and bottom only where it
            // reaches beyond the font's ascent and descent (an inline ∫ does, an inline ∑ does not); limits too
            // close move apart by half the shortfall each (measured: Office's inline ∑ with both limits).
            var shiftUp = 0.0;
            var shiftDown = 0.0;
            if (sup != null)
            {
                shiftUp = Math.Max(U(table.SuperscriptShiftUp, size), sup.Descent + U(table.SuperscriptBottomMin, size));
                if (centered.Ascent > font.Ascent * size)
                    shiftUp = Math.Max(shiftUp, centered.Ascent - U(table.SuperscriptBaselineDropMax, size));
            }
            if (sub != null)
            {
                shiftDown = Math.Max(U(table.SubscriptShiftDown, size), sub.Ascent - U(table.SubscriptTopMax, size));
                if (centered.Descent > font.Descent * size)
                    shiftDown = Math.Max(shiftDown, centered.Descent + U(table.SubscriptBaselineDropMin, size));
            }
            if (sup != null && sub != null)
            {
                var shortfall = U(table.SubSuperscriptGapMin, size) - ((shiftUp - sup.Descent) - (sub.Ascent - shiftDown));
                if (shortfall > 0)
                {
                    shiftUp += shortfall / 2;
                    shiftDown += shortfall / 2;
                }
            }
            // The upper limit after the operator's advance, the lower one its italic correction further left
            // (measured: Office's display integral).
            var scriptsEnd = 0.0;
            if (sup != null)
            {
                result.Add(sup, centered.Width, -shiftUp);
                scriptsEnd = centered.Width + sup.Width;
            }
            if (sub != null)
            {
                result.Add(sub, centered.Width - italic, shiftDown);
                scriptsEnd = Math.Max(scriptsEnd, centered.Width - italic + sub.Width);
            }
            operandX = sup != null || sub != null
                ? Math.Max(centered.Width, scriptsEnd) + Math.Max(gap, U(table.SpaceAfterScript, size))
                : centered.Width + gap;
        }
        if (nary.Element(M + "e") != null)
            result.Add(operand, operandX, 0);
        result.Italic = operand.Italic;
        return new Atom(result, AtomClass.Op) { Right = AtomClass.Ord };
    }

    /// <summary>Limits above and below a centered nucleus (UpperLimit…/LowerLimit… gaps and baseline shifts).</summary>
    MathItem UnderOver(MathItem nucleus, MathItem? over, MathItem? under, double size, double italic)
    {
        var width = Math.Max(nucleus.Width, Math.Max(over?.Width ?? 0, under?.Width ?? 0));
        var result = new ListItem();
        result.Add(nucleus, (width - nucleus.Width) / 2, 0);
        if (over != null)
        {
            // The limit's baseline at least UpperLimitBaselineRiseMin above the nucleus's top, its bottom at least
            // UpperLimitGapMin above it (measured: Office's ∑ limits).
            var rise = nucleus.Ascent + Math.Max(U(table.UpperLimitBaselineRiseMin, size), U(table.UpperLimitGapMin, size) + over.Descent);
            result.Add(over, (width - over.Width) / 2 + italic / 2, -rise);
        }
        if (under != null)
        {
            var drop = nucleus.Descent + Math.Max(U(table.LowerLimitBaselineDropMin, size), U(table.LowerLimitGapMin, size) + under.Ascent);
            result.Add(under, (width - under.Width) / 2 - italic / 2, drop);
        }
        result.Width = width;
        return result;
    }

    // ------------------------------------------------------------------ delimiters

    (MathItem Item, bool Tall) Delimited(XElement d, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        var color = runStyle(d.Element(M + "dPr")?.Element(M + "ctrlPr")?.Element(runProperties)).Color;
        var begin = DelimiterChar(d, "begChr", "(");
        var end = DelimiterChar(d, "endChr", ")");
        var separator = DelimiterChar(d, "sepChr", "|");
        var grow = On(Property(d, "dPr", "grow"), true);
        // The parts of a delimiter with separators are set in text style (measured: Office's "(a|½)" has a text
        // fraction where "(½)" has a display one). Each part spaces against the separators by the classes of its
        // first and last atoms (measured: thin spaces between "|" and a fraction).
        var partEnv = d.Elements(M + "e").Count() > 1 && env.Level == Level.Display ? env with { Level = Level.Text } : env;
        var parts = new List<Atom>();
        foreach (var e in d.Elements(M + "e"))
        {
            var partAtoms = HasContent(e) ? e.Elements().SelectMany(element => Atoms(element, partEnv, baseSize)).ToList()
                : [new Atom(Placeholder(partEnv, baseSize), AtomClass.Ord)];
            var row = Row(partAtoms, partEnv, baseSize);
            parts.Add(partAtoms.Count > 0 ? new Atom(row, partAtoms[0].Class) { Right = partAtoms[^1].Right } : new Atom(row, AtomClass.Ord));
        }
        var axis = U(table.AxisHeight, size);
        var ascent = parts.Count > 0 ? parts.Max(p => p.Item.Ascent) : 0;
        var descent = parts.Count > 0 ? parts.Max(p => p.Item.Descent) : 0;
        // The smallest size at least twice the content's reach from the axis less a shortfall of 630 units (0.31 em),
        // like TeX's \delimitershortfall (measured: the sizes PowerPoint picks around display and text fractions, sums
        // and matrices at 18 and 40 pt bound the shortfall to 613 to 645 units); Word takes the content's height
        // instead of twice its reach in displayed equations (measured with docx/local/ppt-math, the same equations in
        // Word), below display level twice the reach as well (docx/local/mti-i-*, mth-i-binom: an inline fraction in
        // parentheses grown to their third size, an inline binomial to their second, within 0.25 pt).
        var target = (Word && env.Level == Level.Display ? ascent + descent : 2 * Math.Max(ascent - axis, descent + axis)) - U(630, size);
        MathItem Fence(string? chr)
        {
            if (string.IsNullOrEmpty(chr))
                return new SpaceItem();
            var cp = char.ConvertToUtf32(chr, 0);
            return grow ? OnAxis(Stretched(cp, target, size, color, vertically: true), size) : Glyph(cp, size, color);
        }
        // Separators space like ordinary atoms: none next to letters (measured: Office's "(a|b)").
        var atoms = new List<Atom> { new(Fence(begin), AtomClass.Open) };
        for (var i = 0; i < parts.Count; i++)
        {
            if (i > 0)
                atoms.Add(new Atom(Fence(separator), AtomClass.Ord));
            atoms.Add(parts[i]);
        }
        var closing = Fence(end);
        atoms.Add(new Atom(closing, AtomClass.Close));
        var own = string.IsNullOrEmpty(end) ? null : Glyph(char.ConvertToUtf32(end, 0), size, color);
        var tall = own != null && own.Ascent + own.Descent > 0 && closing.Ascent + closing.Descent > 1.5 * (own.Ascent + own.Descent);
        return (Row(atoms, env, baseSize), tall);
    }

    static string? DelimiterChar(XElement d, string name, string fallback)
    {
        var element = d.Element(M + "dPr")?.Element(M + name);
        if (element == null)
            return fallback;
        var value = (string?)element.Attribute(M + "val");
        return value ?? "";
    }

    // ------------------------------------------------------------------ matrices and arrays

    MathItem Matrix(XElement m, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        var rows = m.Elements(M + "mr").Select(r => r.Elements(M + "e").Select(e => Sequence(e.Elements(), env, baseSize)).ToList()).ToList();
        var columns = rows.Count > 0 ? rows.Max(r => r.Count) : 0;
        var widths = Enumerable.Range(0, columns).Select(c => rows.Max(r => c < r.Count ? r[c].Width : 0)).ToArray();
        // Office's default column gap is one em (measured); m:cGapRule 1 and 2 make it one and a half and two, 3
        // sets it in twips (m:cGp).
        var columnGap = Property(m, "mPr", "cGapRule") switch
        {
            "1" => 1.5 * size,
            "2" => 2 * size,
            "3" => (double.TryParse(Property(m, "mPr", "cGp"), out var twips) ? twips : 0) / 20,
            _ => size,
        };
        var spacing = LineSpacing(m.Element(M + "mPr"));
        var justify = m.Element(M + "mPr")?.Element(M + "mcs")?.Elements(M + "mc").Select(mc => Property(mc, "mcPr", "mcJc") ?? "center").ToList() ?? [];
        var grid = new ListItem();
        var y = 0.0;
        var previous = 0.0;
        for (var r = 0; r < rows.Count; r++)
        {
            var ascent = rows[r].Count > 0 ? rows[r].Max(c => c.Ascent) : size * 0.7;
            var descent = rows[r].Count > 0 ? rows[r].Max(c => c.Descent) : size * 0.2;
            y += r > 0 ? RowPitch(previous, ascent, size) * spacing : ascent;
            previous = descent;
            var x = 0.0;
            for (var c = 0; c < columns; c++)
            {
                if (c < rows[r].Count)
                {
                    var cell = rows[r][c];
                    var jc = c < justify.Count ? justify[c] : "center";
                    var dx = jc switch { "left" => 0, "right" => widths[c] - cell.Width, _ => (widths[c] - cell.Width) / 2 };
                    grid.Add(cell, x + dx, y);
                }
                x += widths[c] + (c + 1 < columns ? columnGap : 0);
            }
        }
        return Centered(grid, size);
    }

    /// <summary>
    /// An equation array: rows centered, or, when their text holds "&amp;" alignment points, cut there into columns
    /// that line up, right-aligned before an odd point and left-aligned after it (measured: Office's "x&amp;=1" over
    /// "x+y&amp;=12" lines up the equals signs; a second pair of points starts a further pair of columns without
    /// extra space). Spacing runs across the points as if they were not there.
    /// </summary>
    MathItem EquationArray(XElement eqArr, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        var rows = new List<ListItem>();
        var cuts = new List<List<double>>();
        foreach (var e in eqArr.Elements(M + "e"))
        {
            var atoms = new List<Atom>();
            var markers = new List<int>();
            foreach (var element in e.Elements())
            {
                var elementAtoms = element.Name == M + "r" ? Run(element, env, markers: true, construct: baseSize) : Atoms(element, env, baseSize);
                foreach (var atom in elementAtoms)
                {
                    if (atom.Marker)
                        markers.Add(atoms.Count);
                    else
                        atoms.Add(atom);
                }
            }
            var row = (ListItem)Row(atoms, env, baseSize);
            rows.Add(row);
            cuts.Add(markers.Select(m => m < row.Children.Count ? row.Children[m].X : row.Width).ToList());
        }
        var spacing = LineSpacing(eqArr.Element(M + "eqArrPr"));
        var aligned = cuts.Any(c => c.Count > 0);
        // The columns' widths: each row's pieces between its alignment points.
        var columns = new List<double>();
        List<double> Pieces(int r) => [.. Enumerable.Range(0, cuts[r].Count + 1).Select(j => (j < cuts[r].Count ? cuts[r][j] : rows[r].Width) - (j > 0 ? cuts[r][j - 1] : 0))];
        for (var r = 0; aligned && r < rows.Count; r++)
        {
            var pieces = Pieces(r);
            for (var j = 0; j < pieces.Count; j++)
            {
                if (j == columns.Count)
                    columns.Add(0);
                columns[j] = Math.Max(columns[j], pieces[j]);
            }
        }
        var width = aligned ? columns.Sum() : rows.Count > 0 ? rows.Max(r => r.Width) : 0;
        var grid = new ListItem();
        var y = 0.0;
        for (var r = 0; r < rows.Count; r++)
        {
            y += r > 0 ? RowPitch(rows[r - 1].Descent, rows[r].Ascent, size) * spacing : rows[r].Ascent;
            if (!aligned)
            {
                grid.Add(rows[r], (width - rows[r].Width) / 2, y);
                continue;
            }
            // Each piece moves to its column: the children between two points shift together.
            var pieces = Pieces(r);
            var shifts = new double[pieces.Count];
            for (var j = 0; j < pieces.Count; j++)
            {
                var start = columns.Take(j).Sum() + (j % 2 == 0 ? columns[j] - pieces[j] : 0);
                shifts[j] = start - (j > 0 ? cuts[r][j - 1] : 0);
            }
            var placed = new ListItem();
            foreach (var (item, x, dy) in rows[r].Children)
            {
                var piece = cuts[r].Count(c => c <= x + 1e-9);
                placed.Add(item, x + shifts[piece], dy);
            }
            grid.Add(placed, 0, y);
        }
        grid.Width = width;
        return Centered(grid, size);
    }

    /// <summary>
    /// The baseline distance of stacked rows at single spacing (measured: Office's matrices and equation arrays): a
    /// line of the math font, or more when the rows' ink would come closer than the font's line gap and the math
    /// leading.
    /// </summary>
    double RowPitch(double previousDescent, double nextAscent, double size) =>
        Math.Max((font.Ascent + font.Descent + font.LineGap) * size, previousDescent + nextAscent + font.LineGap * size + U(table.MathLeading, size));

    /// <summary>The row spacing of a matrix or equation array (m:rSpRule): single, one and a half or double.</summary>
    static double LineSpacing(XElement? properties) =>
        (string?)properties?.Element(M + "rSpRule")?.Attribute(M + "val") switch { "1" => 1.5, "2" => 2, _ => 1 };

    /// <summary>A block whose rows start at y = 0 from its top, moved so that its middle is on the math axis.</summary>
    MathItem Centered(ListItem block, double size)
    {
        var height = block.Ascent + block.Descent;
        var axis = U(table.AxisHeight, size);
        var result = new ListItem();
        // block.Ascent is the first row's ascent above y = 0 … top is −block.Ascent.
        var top = -block.Ascent;
        result.Add(block, 0, -(top + height / 2) - axis);
        return result;
    }

    // ------------------------------------------------------------------ accents, bars, group characters, limits

    MathItem Accent(XElement acc, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        var color = runStyle(acc.Element(M + "accPr")?.Element(M + "ctrlPr")?.Element(runProperties)).Color;
        var chr = Property(acc, "accPr", "chr") is { Length: > 0 } c ? char.ConvertToUtf32(c, 0) : 0x0302;
        var nucleus = Base(acc, env.Crampd, baseSize);
        // Over a single character the accent keeps its size, centered on the character's top accent attachment
        // point (italic letters lean right); over more it grows to the largest size not wider than them, centered
        // (measured: Office's hat over a letter, arrow over two).
        var glyph = nucleus as GlyphItem ?? (nucleus is ListItem { Children: [(GlyphItem only, _, _)] } ? only : null);
        var accent = glyph != null ? Glyph(chr, size, color) : Stretched(chr, nucleus.Width, size, color, vertically: false, fit: true);
        // Combining marks sit over x-height letters as designed; taller bases raise them.
        var lift = Math.Max(0, nucleus.Ascent - U(table.AccentBaseHeight, size));
        var accentCenter = AccentCenter(accent, size);
        var baseCenter = glyph != null && table.TopAccentAttachment(glyph.Glyph) is { } attach ? U(attach, glyph.Size) : nucleus.Width / 2;
        var result = new ListItem();
        result.Add(nucleus, 0, 0);
        result.Add(accent, baseCenter - accentCenter, -lift);
        result.Width = nucleus.Width;
        result.Italic = nucleus.Italic;
        return result;
    }

    /// <summary>Where an accent glyph centers: its attachment point, else the middle of its ink.</summary>
    double AccentCenter(MathItem accent, double size)
    {
        if (accent is GlyphItem glyph)
        {
            if (table.TopAccentAttachment(glyph.Glyph) is { } attach)
                return U(attach, size);
            var (left, _, right, _) = font.GlyphBox(glyph.Glyph);
            return U((left + right) / 2, size);
        }
        return accent.Width / 2;
    }

    MathItem Bar(XElement bar, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        var color = runStyle(bar.Element(M + "barPr")?.Element(M + "ctrlPr")?.Element(runProperties)).Color;
        var top = Property(bar, "barPr", "pos") == "top";
        var nucleus = Sequence(Child(bar, "e"), top ? env.Crampd : env, baseSize);
        var result = new ListItem();
        result.Add(nucleus, 0, 0);
        if (top)
        {
            var thickness = U(table.OverbarRuleThickness, size);
            var bottom = nucleus.Ascent + U(table.OverbarVerticalGap, size);
            result.Add(new RuleItem { Color = color, Width = nucleus.Width, Ascent = bottom + thickness, Descent = -bottom }, 0, 0);
            result.Ascent = Math.Max(result.Ascent, bottom + thickness + U(table.OverbarExtraAscender, size));
        }
        else
        {
            var thickness = U(table.UnderbarRuleThickness, size);
            var topEdge = nucleus.Descent + U(table.UnderbarVerticalGap, size);
            result.Add(new RuleItem { Color = color, Width = nucleus.Width, Ascent = -topEdge, Descent = topEdge + thickness }, 0, 0);
            result.Descent = Math.Max(result.Descent, topEdge + thickness + U(table.UnderbarExtraDescender, size));
        }
        result.Width = nucleus.Width;
        return result;
    }

    MathItem GroupCharacter(XElement group, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        var color = runStyle(group.Element(M + "groupChrPr")?.Element(M + "ctrlPr")?.Element(runProperties)).Color;
        var chr = Property(group, "groupChrPr", "chr") is { Length: > 0 } c ? char.ConvertToUtf32(c, 0) : 0x23DF;
        var above = Property(group, "groupChrPr", "pos") == "top";
        // m:vertJc says which of the two stands on the baseline: the upper one (top, what Office reads when it is
        // missing) or the lower one. When that is the character, the base goes beside it like a limit, in script
        // size (measured: Office's ⏞ with vertJc top).
        var upperOnBaseline = Property(group, "groupChrPr", "vertJc") != "bot";
        if (above == upperOnBaseline)
        {
            var limit = Sequence(Child(group, "e"), above ? env.Sub : env.Sup, baseSize);
            var character = new ListItem();
            character.Add(Stretched(chr, limit.Width, size, color, vertically: false, fit: true), 0, 0);
            return above ? UnderOver(character, null, limit, size, 0) : UnderOver(character, limit, null, size, 0);
        }
        var nucleus = Sequence(Child(group, "e"), env, baseSize);
        var brace = Stretched(chr, nucleus.Width, size, color, vertically: false, fit: true);
        var width = Math.Max(nucleus.Width, brace.Width);
        var result = new ListItem();
        result.Add(nucleus, (width - nucleus.Width) / 2, 0);
        if (above)
            result.Add(brace, (width - brace.Width) / 2, -(nucleus.Ascent + U(table.StretchStackGapBelowMin, size) + brace.Descent));
        else
            result.Add(brace, (width - brace.Width) / 2, nucleus.Descent + U(table.StretchStackGapAboveMin, size) + brace.Ascent);
        result.Width = width;
        return result;
    }

    MathItem Limit(XElement limit, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        // The base's last letter keeps its italic correction for scripts after the stack, outside its width (measured
        // with docx/local/mls-*: x with 6 above as wide as x, its superscript 0.48 pt further on than its subscript).
        var nucleus = Sequence(Child(limit, "e"), env, baseSize, closes: false);
        var lim = Argument(limit, "lim", limit.Name.LocalName == "limLow" ? env.Sub : env.Sup, baseSize);
        var stack = limit.Name.LocalName == "limLow" ? UnderOver(nucleus, null, lim, size, 0) : UnderOver(nucleus, lim, null, size, 0);
        stack.Italic = nucleus.Italic;
        return stack;
    }

    IEnumerable<Atom> Function(XElement func, Env env, double size)
    {
        var name = Sequence(Child(func, "fName"), env, size);
        // A thin space between the name and its argument, also an opening delimiter (measured: Word's "lim (1 + 1/n)"
        // and "cos nπx/L" keep 3/18 em between them).
        var atoms = new List<Atom> { new(name, AtomClass.Op) { FunctionName = true } };
        if (func.Element(M + "e") is { } argument && !HasContent(argument))
            atoms.Add(new Atom(Placeholder(env, size), AtomClass.Ord));
        else
            foreach (var element in Child(func, "e"))
                atoms.AddRange(Atoms(element, env, size));
        // The function spaces as an inner atom against what follows it, its argument a box of its own, whose last
        // letter keeps its italic correction (measured with docx/local/mtf-*: "sin t" then x, (1), "," or "cos u"
        // 3/18 em apart, x with t's correction too; a closing delimiter none, "+" and "=" as after an ordinary atom;
        // mtl-*-op).
        atoms[^1] = atoms[^1] with { Right = AtomClass.Inner, Closes = true };
        return atoms;
    }

    MathItem BorderBox(XElement box, Env env, double baseSize)
    {
        var size = Sized(baseSize, env);
        var color = runStyle(box.Element(M + "borderBoxPr")?.Element(M + "ctrlPr")?.Element(runProperties)).Color;
        var nucleus = Sequence(Child(box, "e"), env, baseSize);
        // Word draws lines of the rule thickness the overbar's gap away from the content: from its ink above and
        // below, from its advance (the last letter's italic correction with it) beside it. A hidden side takes its gap
        // along, the other lines ending at the content's edge there; the horizontal strike-through runs through the
        // middle of the content's ink (measured with docx/local/mbx-48: boxes in Cambria Math 48 pt around c, b and y
        // with all sides, each side hidden, a horizontal strike, within 5 units of Word's; LibreOffice's
        // extras-ooxmlexport/math-color-ctrlpr: c with hideTop, its sides up to c's top; math-overstrike).
        // PowerPoint draws them so, too, strikes on the axis and keeps the underbar's extra room below the box (measured with a, g, H and a
        // fraction at ten sizes, and a strike as long as its letter).
        var thickness = U(table.OverbarRuleThickness, size);
        var gap = U(table.OverbarVerticalGap, size);
        bool Hidden(string side) => On(Property(box, "borderBoxPr", side), false);
        var (top, bottom, left, right) = (!Hidden("hideTop"), !Hidden("hideBot"), !Hidden("hideLeft"), !Hidden("hideRight"));
        double Margin(bool shown) => shown ? gap + thickness : 0;
        var (a, d) = (nucleus.Ascent + Margin(top), nucleus.Descent + Margin(bottom));
        var outer = Margin(left) + nucleus.Width + Margin(right);
        var result = new ListItem();
        result.Add(nucleus, Margin(left), 0);
        if (top) result.Add(new RuleItem { Color = color, Width = outer, Ascent = a, Descent = -(a - thickness) }, 0, 0);
        if (bottom) result.Add(new RuleItem { Color = color, Width = outer, Ascent = -(d - thickness), Descent = d }, 0, 0);
        if (left) result.Add(new RuleItem { Color = color, Width = thickness, Ascent = a, Descent = d }, 0, 0);
        if (right) result.Add(new RuleItem { Color = color, Width = thickness, Ascent = a, Descent = d }, outer - thickness, 0);
        if (On(Property(box, "borderBoxPr", "strikeH"), false))
        {
            var middle = Word ? (nucleus.Ascent - nucleus.Descent) / 2 : U(table.AxisHeight, size);
            result.Add(new RuleItem { Color = color, Width = outer, Ascent = middle + thickness / 2, Descent = -(middle - thickness / 2) }, 0, 0);
        }
        if (On(Property(box, "borderBoxPr", "strikeV"), false))
            result.Add(new RuleItem { Color = color, Width = thickness, Ascent = a, Descent = d }, (outer - thickness) / 2, 0);
        if (!Word)
            result.Descent += U(table.UnderbarExtraDescender, size);
        result.Width = outer;
        return result;
    }

    MathItem Phantom(XElement phant, Env env, double size)
    {
        var nucleus = Sequence(Child(phant, "e"), env, size);
        var show = On(Property(phant, "phantPr", "show"), true);
        var item = show ? nucleus : new SpaceItem { Width = nucleus.Width, Ascent = nucleus.Ascent, Descent = nucleus.Descent };
        var result = new ListItem();
        result.Add(item, 0, 0);
        if (On(Property(phant, "phantPr", "zeroWid"), false)) result.Width = 0;
        if (On(Property(phant, "phantPr", "zeroAsc"), false)) result.Ascent = 0;
        if (On(Property(phant, "phantPr", "zeroDesc"), false)) result.Descent = 0;
        return result;
    }
}
