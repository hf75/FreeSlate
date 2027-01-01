using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Text;

namespace FreeSlate.Pptx;

public sealed partial class TextRenderer
{
    /// <summary>A text with all it stands on, for those who say it in another format.</summary>
    internal Looks LooksOf(TextChain chain) => new(this, TxBody(chain.Shapes[0].Element)!, [.. chain.Shapes.Select(s => TxBody(s.Element)?.Element(Ns.A + "bodyPr"))], BuildSources(chain));

    /// <summary>The text of a table's cell, above it what the parts of the table's style say.</summary>
    internal Looks LooksOfCell(XElement txBody, IReadOnlyList<XElement> tableStyles) => new(this, txBody, [], CellSources(txBody, tableStyles));

    /// <summary>The letters of a part of a chart, the first layer the strongest (see <see cref="ChartStyle"/>).</summary>
    internal RunLook LettersOf(IEnumerable<XElement?> layers) => new(this, null, (List<Source>)[.. ChartSources(layers), ChartFont], 0);

    /// <summary>A text of its own in a chart (see <see cref="ChartRich"/>).</summary>
    internal Looks LooksOf(XElement rich, IEnumerable<XElement?> layers, bool paragraphs)
    {
        if (!paragraphs)
        {
            rich = new XElement(rich);
            rich.Elements(Ns.A + "p").Elements(Ns.A + "pPr").Elements(Ns.A + "defRPr").Remove();
        }
        var sources = new List<Source>();
        if (rich.Element(Ns.A + "lstStyle") is { } own) sources.Add(new ListStyleSource(own));
        return new(this, rich, [rich.Element(Ns.A + "bodyPr")], (List<Source>)[.. sources, .. ChartSources(layers), ChartFont]);
    }

    List<Source> CellSources(XElement txBody, IReadOnlyList<XElement> tableStyles)
    {
        var sources = new List<Source>();
        if (txBody.Element(Ns.A + "lstStyle") is { } own) sources.Add(new ListStyleSource(own));
        sources.AddRange(tableStyles.Select(t => new TableTextSource(t)));
        if (slide.Master?.Root?.Element(Ns.P + "txStyles")?.Element(Ns.P + "otherStyle") is { } other) sources.Add(new ListStyleSource(other));
        if (slide.Presentation.DefaultTextStyle is { } defaults) sources.Add(new ListStyleSource(defaults));
        return sources;
    }

    /// <summary>What a text body, its paragraphs and its runs say after all they inherit.</summary>
    internal sealed class Looks
    {
        readonly TextRenderer text;
        readonly List<XElement?> bodies;
        readonly List<Source> sources;

        internal Looks(TextRenderer text, XElement holder, List<XElement?> bodies, object sources) => (this.text, Holder, this.bodies, this.sources) = (text, holder, bodies, (List<Source>)sources);

        /// <summary>The body itself, which holds the paragraphs.</summary>
        public XElement Holder { get; }

        public string? Attribute(XName name) => bodies.Select(b => b?.Attribute(name)?.Value).FirstOrDefault(v => v != null);

        public XElement? Element(params ReadOnlySpan<string> names)
        {
            foreach (var body in bodies)
            {
                foreach (var element in body?.Elements() ?? [])
                {
                    if (names.Contains(element.Name.LocalName))
                        return element;
                }
            }
            return null;
        }

        /// <summary>The distance of the text from an edge of its shape, in points.</summary>
        public double Inset(string attribute, long otherwise) => (long.TryParse(Attribute(attribute), out var value) ? value : otherwise) / Units.EmuPerPoint;

        /// <summary>The paragraphs with the numbers those of numbered lists have.</summary>
        public IEnumerable<ParagraphLook> Paragraphs()
        {
            var counters = new Numbering();
            foreach (var p in Holder.Elements(Ns.A + "p"))
            {
                var look = Paragraph(p);
                look.Count(counters);
                yield return look;
            }
        }

        public ParagraphLook Paragraph(XElement p) => new(text, p, sources);

        /// <summary>What a paragraph of a level looks like that says nothing of its own.</summary>
        public ParagraphLook Level(int level) => new(text, new XElement(Ns.A + "p", level > 0 ? new XElement(Ns.A + "pPr", new XAttribute("lvl", level)) : null), sources);
    }

    /// <summary>What a paragraph says after all it inherits.</summary>
    internal sealed class ParagraphLook
    {
        readonly TextRenderer text;
        readonly List<Source> sources;
        readonly XElement? properties;

        internal ParagraphLook(TextRenderer text, XElement p, object sources)
        {
            (this.text, Holder, properties) = (text, p, p.Element(Ns.A + "pPr"));
            Level = Math.Clamp(properties.Int("lvl") ?? 0, 0, 8);
            this.sources = properties?.Element(Ns.A + "defRPr") is { } defaults
                ? [new ListStyleSource(new XElement(Ns.A + "lstStyle", new XElement(Ns.A + $"lvl{Level + 1}pPr", defaults))), .. (List<Source>)sources] : (List<Source>)sources;
        }

        public XElement Holder { get; }

        /// <summary>The level of its list, from 0.</summary>
        public int Level { get; }

        /// <summary>The number a numbered paragraph has; 0 for others.</summary>
        public int Number { get; private set; }

        /// <summary>Whether it shows anything a label could stand before.</summary>
        public bool Speaks { get; private set; }

        public string? Attribute(string name) => ParagraphAttr(properties, sources, Level, name);

        public XElement? Element(params string[] names) => ParagraphElement(properties, sources, Level, names);

        /// <summary>A length among its attributes, in points.</summary>
        public double Length(string name) => long.TryParse(Attribute(name), out var value) ? value / Units.EmuPerPoint : 0;

        /// <summary>The label before it: none, a sign, a number or a picture (buNone, buChar, buAutoNum, buBlip).</summary>
        public XElement? Label => Element("buNone", "buChar", "buAutoNum", "buBlip") is { } label && label.Name.LocalName != "buNone" ? label : null;

        /// <summary>The distance before or after it and between its lines, as shares of its lines' height or in points.</summary>
        public ParagraphSpace Space(string which) => TextRenderer.Space(Element(which));

        public RunLook Run(XElement? rPr) => new(text, rPr, sources, Level);

        /// <summary>How the mark at its end is set, which gives an empty paragraph its height.</summary>
        public RunLook End => Run(Holder.Element(Ns.A + "endParaRPr"));

        /// <summary>What its first letters look like.</summary>
        public RunLook First => Holder.Elements().FirstOrDefault(e => e.Name.LocalName is "r" or "fld") is { } run ? Run(run.Element(Ns.A + "rPr")) : End;

        /// <summary>Counts it among the paragraphs of its text as the renderer does (see <see cref="Bullet"/>).</summary>
        internal void Count(object numbering)
        {
            var counters = (Numbering)numbering;
            Speaks = Holder.Elements().Any(e => e.Name.LocalName is "r" or "fld" && (e.Name.LocalName == "fld" || e.Element(Ns.A + "t")?.Value.Length > 0) || e.Name == Equations.Equation.A14 + "m");
            if (Speaks)
            {
                for (var i = Level + 1; i < Numbering.Levels; i++)
                    counters.Reset(i);
                if (Label is { Name.LocalName: "buAutoNum" } label)
                {
                    Number = counters.Next(Level, label.Str("type") ?? "arabicPeriod", label.Int("startAt") ?? 1);
                    return;
                }
            }
            counters.Reset(Level);
        }

        /// <summary>What a field says now: the page's number or the day, else what is kept with it.</summary>
        public string Said(XElement field) => text.FieldText(field);
    }

    /// <summary>What letters say after all they inherit.</summary>
    internal sealed class RunLook
    {
        readonly TextRenderer text;
        readonly XElement? properties;
        readonly List<Source> sources;
        readonly int level;

        internal RunLook(TextRenderer text, XElement? rPr, object sources, int level) => (this.text, properties, this.sources, this.level) = (text, rPr, (List<Source>)sources, level);

        /// <summary>What resolves the colors and fonts it names.</summary>
        public TextRenderer Text => text;

        public string? Attribute(string name) => RunAttr(properties, sources, level, name);

        public XElement? Element(params string[] names) => RunElement(properties, sources, level, names);

        public bool Flag(string name) => Attribute(name) is "1" or "true";

        public double Size => double.TryParse(Attribute("sz"), NumberStyles.Float, CultureInfo.InvariantCulture, out var size) ? size / 100 : 18;

        /// <summary>What a click on it does (a:hlinkClick).</summary>
        public XElement? Link => properties?.Element(Ns.A + "hlinkClick");

        /// <summary>Whether it is a link that has the theme's color for those.</summary>
        public bool LinkColored => Link is { } link && link.Descendants(HyperlinkColor + "hlinkClr").FirstOrDefault()?.Str("val") != "tx";

        /// <summary>The letters' color; of a link that of the theme's links.</summary>
        public RgbColor Color => LinkColored ? text.Colors.Resolve(new XElement(Ns.A + "schemeClr", new XAttribute("val", "hlink"))) : text.RunColor(properties, sources, level);

        /// <summary>The line under it; a link has one where it says nothing of it.</summary>
        public string? Underline => Link != null && properties?.Attribute("u") == null ? "sng" : Attribute("u") is { } u && u != "none" ? u : null;

        /// <summary>The color of an underline that has one of its own.</summary>
        public RgbColor? UnderlineColor => Element("uLn", "uLnTx") is { Name.LocalName: "uLn" } line && FillReader.FindFill(line) is { } lineFill ? text.Colors.ResolveChild(lineFill)
            : Element("uFill", "uFillTx") is { Name.LocalName: "uFill" } own && FillReader.FindFill(own) is { } fill ? text.Colors.ResolveChild(fill) : null;

        public RgbColor? Highlight => Element("highlight") is { } highlight ? text.Colors.ResolveChild(highlight) : null;

        /// <summary>The line round the letters, where they have one.</summary>
        public Outline? Outline => Element("ln") is { } line && OutlineReader.Merge([(line, text.Colors)]) is { Visible: true } outline ? outline : null;

        /// <summary>Whether the letters are left empty (a:noFill).</summary>
        public bool Hollow => Element(FillNames)?.Name.LocalName == "noFill";

        public XElement? Effects => Element("effectLst");

        /// <summary>What fills letters that are not of one color: a gradient, a pattern or a picture.</summary>
        public Fill? Painted => Element(FillNames) is { Name.LocalName: "gradFill" or "pattFill" or "blipFill" } fill ? text.Filled(fill) : null;

        /// <summary>The font for letters of a side: Latin, East Asian or complex; null where nothing names one.</summary>
        public string? Family(FontSlot slot)
        {
            var element = slot switch { FontSlot.EastAsian => "ea", FontSlot.Complex => "cs", _ => "latin" };
            var named = Element(element);
            if (slot == FontSlot.Latin)
                return text.Typeface(named) ?? text.LatinFromEastAsian(named, Attribute("lang"), Attribute("altLang")) ?? (text.InWord ? text.Colors.Theme.MinorLatin : UnnamedLatin);
            return text.Typeface(named);
        }

        /// <summary>The font the theme has for a script, or else the one Office takes for it, where the letters name none.</summary>
        public string Scripted(FontSlot slot, string? script)
        {
            if (slot == FontSlot.EastAsian)
                script = Scripts.EastAsianScript(Attribute("lang"), script);
            var major = Element("latin").Str("typeface") is "+mj-lt";
            return (script != null ? text.Colors.Theme.ScriptFonts.GetValueOrDefault((major, script)) : null) ?? Scripts.Fallbacks(slot, script)[0];
        }

        /// <summary>The font its private characters are taken from (a:sym).</summary>
        public string? Symbols => text.Typeface(Element("sym"));
    }

    bool InWord => slide.Presentation.Word;

    Fill? Filled(XElement fill) => FillReader.Read(fill, Colors, slide.Images(linkPart ?? slide.SlidePart), slide.ImageSizes(linkPart ?? slide.SlidePart));

    /// <summary>The equations of an element (a14:m), set among letters that look like these, whole.</summary>
    internal List<Equations.Equation> EquationsOf(XElement element, RunLook letters) =>
        Equations.Equation.Read([element], fonts, rPr => new Equations.MathRunStyle(rPr.Long("sz") is { } size ? size / 100.0 : letters.Size, letters.Color),
            alone: element.Element(Equations.MathLayout.M + "oMathPara") != null);

    /// <summary>The color a label or another part of a paragraph names.</summary>
    internal RgbColor? ColorOf(XElement? parent) => Colors.ResolveChild(parent);

    /// <summary>The font a name stands for, the theme's among them.</summary>
    internal string? FamilyOf(XElement? font) => Typeface(font);
}
