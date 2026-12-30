using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Docx;

/// <summary>
/// Character formatting as one level of the style hierarchy states it (catalog: run.basic, run.decoration,
/// run.spacing, run.hidden): every property is null until a w:rPr sets it. <see cref="Apply"/> lays a w:rPr over it.
/// </summary>
public sealed class RunFormat
{
    // Fonts per slot (catalog: font.theme): ascii, hAnsi, eastAsia, cs, each a name or a theme font.
    public string? Ascii, HAnsi, EastAsia, ComplexScript;
    public string? AsciiTheme, HAnsiTheme, EastAsiaTheme, ComplexScriptTheme;
    public string? Hint;

    /// <summary>Font sizes in points (w:sz, w:szCs are half-points).</summary>
    public double? Size, SizeComplex;

    // Toggle properties (ISO/IEC 29500 17.7.3).
    public bool? Bold, BoldComplex, Italic, ItalicComplex, Caps, SmallCaps, Strike, Emboss, Imprint, Outline, Shadow, Vanish;

    public bool? DoubleStrike, SpecVanish, WebHidden, RightToLeft, UseComplexScript, NoProof;

    /// <summary>
    /// The direction of a w:bdo (an override: the run reads in this direction whatever its characters) and of a w:dir
    /// (an embedding) around the run: "rtl", "ltr" or null (catalog: run.complexScript).
    /// </summary>
    public string? Override, Embedding;

    /// <summary>
    /// East Asian emphasis marks (w:em: dot, comma, circle, underDot), two lines in one (w:eastAsianLayout w:combine) and
    /// text set across the line (w:eastAsianLayout w:vert: horizontal in vertical text).
    /// </summary>
    public string? Emphasis, CombineBrackets;
    public bool? CombineLines, AcrossLine;

    /// <summary>Whether text set across the line runs down the page, as letters of OpenDocument texts may, and not up (see <see cref="Wml.Own"/>); null for Word's.</summary>
    internal bool? AcrossDown;

    /// <summary>What the letters make their line reach above and below the baseline in points where it is not what their font does (see <see cref="Wml.Own"/>).</summary>
    public (double Above, double Below)? Reach;

    /// <summary>The tracked change the run belongs to and its tracked formatting change, in the markup view (catalog: review.revisions).</summary>
    public RevisionMark? Revision;
    public FormatChange? Change;

    /// <summary>
    /// Whether the run is tracked deleted text outside the markup view: hidden, but autofit tables measure it
    /// (TableLayout, ParagraphLayout.Widths).
    /// </summary>
    public bool Deleted;

    /// <summary>w:color: hex RGB or "auto", with its theme color and tint or shade.</summary>
    public string? Color, ThemeColor, ThemeTint, ThemeShade;

    /// <summary>w:u: the underline style and its color.</summary>
    public string? Underline, UnderlineColor;

    /// <summary>A line above the letters, which only OpenDocument knows (fs:overline, see Wml.Own): its kind as w:u has them, and its color.</summary>
    public string? Overline, OverlineColor;

    /// <summary>w:bdr: the border around the run's text (catalog: run.decoration).</summary>
    public BorderLine? Border;

    public string? Highlight;

    /// <summary>w:shd: pattern, pattern color and fill.</summary>
    public string? ShadingPattern, ShadingColor, ShadingFill;

    /// <summary>w:vertAlign: superscript, subscript or baseline.</summary>
    public string? VerticalAlign;

    /// <summary>Raised or lowered text (w:position, half-points) and character spacing (w:spacing, twips), in points.</summary>
    public double? Position, Spacing;

    /// <summary>
    /// What OpenDocument texts say of raised letters beyond what Word knows (see <see cref="Wml.Own"/>): how large they are as a share of
    /// the letters around them (with <see cref="VerticalAlign"/>) or the size of these in points (with <see cref="Position"/>), and how far
    /// they are raised as a share of the height of a line of these; null for as far as their line reaches.
    /// </summary>
    public (double Size, double? Rise)? Script, Lift;

    /// <summary>Kerning from this font size on (w:kern, half-points), in points; 0 turns kerning off.</summary>
    public double? Kern;

    /// <summary>Horizontal scale in percent (w:w).</summary>
    public double? Scale;

    /// <summary>The width the run's text is fit to (w:fitText, here in points) and the id that joins runs fit together.</summary>
    public double? FitText;
    public string? FitTextId;

    public string? Language, LanguageEastAsia, LanguageBidi;

    /// <summary>w14:ligatures (catalog: run.openType).</summary>
    public string? Ligatures;

    /// <summary>w14:numForm (lining, oldStyle) and w14:numSpacing (proportional, tabular); default leaves the font's.</summary>
    public string? NumberForm, NumberSpacing;

    /// <summary>The stylistic sets of w14:stylisticSets (1 to 20).</summary>
    public int[]? StylisticSets;

    /// <summary>w14:cntxtAlts: contextual alternates.</summary>
    public bool? ContextualAlternates;

    /// <summary>Text effects (catalog: run.textEffects): the w14 elements of glow, shadow, reflection, outline, fill and 3D.</summary>
    public XElement? Glow, TextShadow, Reflection, TextOutline, TextFill, Props3D, Scene3D;

    public string? Style;

    /// <summary>The run the format is a w:r's, as Word tells its runs apart: its w:rPr as written, w:rsidRPr and w:rsidR.</summary>
    public (string Properties, string? PropertiesRevision, string? Revision)? Source;

    public RunFormat Clone() => (RunFormat)MemberwiseClone();

    /// <summary>
    /// What a run's format was resolved from: its own properties, character style and table style level, and the
    /// instance resolved (a format changed after it, a clone, is not this one), to resolve it again under another
    /// paragraph style; null for formats not of a run.
    /// </summary>
    internal (RunFormat Direct, string? CharacterStyle, RunFormat? Table, RunFormat Resolved)? Origin { get; set; }

    /// <summary>Lays the properties a w:rPr sets over this format.</summary>
    public void Apply(XElement? rPr)
    {
        if (rPr == null)
            return;
        if (rPr.HasAttributes && rPr.OwnNumber("above") is { } above)
            Reach = (above / 20, (rPr.OwnNumber("below") ?? 0) / 20);
        foreach (var e in rPr.Elements())
        {
            if (e.Name == Wml.Own + "overline")
                (Overline, OverlineColor) = (e.Val() ?? Overline, Wml.HexColor(e.Attr("color")) ?? OverlineColor);
            if (e.Name.Namespace == Wml.W14)
            {
                var value = (string?)e.Attribute(Wml.W14 + "val");
                switch (e.Name.LocalName)
                {
                    case "ligatures": Ligatures = value; break;
                    case "numForm": NumberForm = value; break;
                    case "numSpacing": NumberSpacing = value; break;
                    case "cntxtAlts": ContextualAlternates = value is null or "1" or "true" or "on"; break;
                    case "glow": Glow = e; break;
                    case "shadow": TextShadow = e; break;
                    case "reflection": Reflection = e; break;
                    case "textOutline": TextOutline = e; break;
                    case "textFill": TextFill = e; break;
                    case "props3d": Props3D = e; break;
                    case "scene3d": Scene3D = e; break;
                    case "stylisticSets":
                        StylisticSets = e.Elements(Wml.W14 + "styleSet")
                            .Where(s => (string?)s.Attribute(Wml.W14 + "val") is null or "1" or "true" or "on")
                            .Select(s => int.TryParse((string?)s.Attribute(Wml.W14 + "id"), out var id) ? id : 0)
                            .Where(id => id is >= 1 and <= 20).ToArray();
                        break;
                }
                continue;
            }
            if (e.Name.Namespace != Wml.W)
                continue;
            switch (e.Name.LocalName)
            {
                case "rStyle": Style = e.Val(); break;
                case "rFonts":
                {
                    // An empty font name names nothing: the slot keeps the font it had (LibreOffice's
                    // extras-ooxmlexport/font-name-is-empty: w:ascii="" prints in the style's Calibri).
                    string? Named(string name) => e.Attr(name) is { Length: > 0 } font && !string.IsNullOrWhiteSpace(font) ? font : null;
                    Ascii = Named("ascii") ?? Ascii;
                    HAnsi = Named("hAnsi") ?? HAnsi;
                    EastAsia = Named("eastAsia") ?? EastAsia;
                    ComplexScript = Named("cs") ?? ComplexScript;
                    // A font named directly replaces a theme font of the same slot set at a lower level.
                    AsciiTheme = e.Attr("asciiTheme") ?? (Named("ascii") != null ? null : AsciiTheme);
                    HAnsiTheme = e.Attr("hAnsiTheme") ?? (Named("hAnsi") != null ? null : HAnsiTheme);
                    EastAsiaTheme = e.Attr("eastAsiaTheme") ?? (Named("eastAsia") != null ? null : EastAsiaTheme);
                    ComplexScriptTheme = e.Attr("cstheme") ?? (Named("cs") != null ? null : ComplexScriptTheme);
                    Hint = e.Attr("hint") ?? Hint;
                    break;
                }
                case "sz": Size = Points(e) ?? Size; break;
                case "szCs": SizeComplex = Points(e) ?? SizeComplex; break;
                case "b": Bold = e.OnOff(); break;
                case "bCs": BoldComplex = e.OnOff(); break;
                case "i": Italic = e.OnOff(); break;
                case "iCs": ItalicComplex = e.OnOff(); break;
                case "caps": Caps = e.OnOff(); break;
                case "smallCaps": SmallCaps = e.OnOff(); break;
                case "strike": Strike = e.OnOff(); break;
                case "dstrike": DoubleStrike = e.OnOff(); break;
                case "emboss": Emboss = e.OnOff(); break;
                case "imprint": Imprint = e.OnOff(); break;
                case "outline": Outline = e.OnOff(); break;
                case "shadow": Shadow = e.OnOff(); break;
                case "vanish": Vanish = e.OnOff(); break;
                case "specVanish": SpecVanish = e.OnOff(); break;
                case "webHidden": WebHidden = e.OnOff(); break;
                case "rtl": RightToLeft = e.OnOff(); break;
                case "cs": UseComplexScript = e.OnOff(); break;
                case "noProof": NoProof = e.OnOff(); break;
                case "color":
                    Color = Wml.HexColor(e.Val()) ?? Color;
                    ThemeColor = e.Attr("themeColor");
                    ThemeTint = e.Attr("themeTint");
                    ThemeShade = e.Attr("themeShade");
                    break;
                case "u":
                    Underline = e.Val() ?? Underline;
                    UnderlineColor = Wml.HexColor(e.Attr("color")) ?? UnderlineColor;
                    break;
                case "highlight": Highlight = e.Val(); break;
                case "bdr": Border = BorderLine.Read(e); break;
                case "shd":
                    ShadingPattern = e.Val();
                    ShadingColor = Wml.HexColor(e.Attr("color"));
                    ShadingFill = Wml.HexColor(e.Attr("fill"));
                    break;
                case "vertAlign": (VerticalAlign, Script) = (e.Val(), e.OwnNumber("size") is { } share ? (share / 100, e.OwnNumber("rise") / 100) : null); break;
                case "em": Emphasis = e.Val(); break;
                case "eastAsianLayout":
                    CombineLines = e.Attr("combine") is { } combine ? combine is "1" or "true" or "on" : CombineLines;
                    CombineBrackets = e.Attr("combineBrackets") ?? CombineBrackets;
                    AcrossLine = e.Attr("vert") is { } across ? across is "1" or "true" or "on" : AcrossLine;
                    AcrossDown = (string?)e.Attribute(Wml.Own + "turn") is { } turn ? turn == "down" : AcrossDown;
                    break;
                case "position":
                    if (e.HalfPoints("val") is { } position)
                        (Position, Lift) = (position, e.OwnNumber("of") is { } around ? (around, e.OwnNumber("rise") / 100) : null);
                    break;
                case "spacing": Spacing = e.Twips("val") ?? Spacing; break;
                case "kern": Kern = e.HalfPoints("val") ?? Kern; break;
                // A scale of none or less Word ignores (docx/external/libreoffice/extras-ooxmlexport/tdf106001:
                // w:w 0 prints at 100 %).
                case "w": Scale = e.Number("val") is > 0 and var scale ? scale : Scale; break;
                case "fitText":
                    FitText = e.Twips("val") ?? FitText;
                    FitTextId = e.Attr("id") ?? FitTextId;
                    break;
                case "lang":
                    Language = e.Val() ?? Language;
                    LanguageEastAsia = e.Attr("eastAsia") ?? LanguageEastAsia;
                    LanguageBidi = e.Attr("bidi") ?? LanguageBidi;
                    break;
            }
        }
    }

    /// <summary>A size in points: in whole half-points, as Word has them, or the exact one an OpenDocument text says beside it.</summary>
    static double? Points(XElement size) =>
        size.HalfPoints("val") is not { } half ? null : size.OwnNumber("points") is { } exact && Math.Abs(exact - half) < 0.26 ? exact : half;

    /// <summary>The toggle properties of this level.</summary>
    public static readonly string[] Toggles = ["Bold", "BoldComplex", "Italic", "ItalicComplex", "Caps", "SmallCaps", "Strike", "Emboss", "Imprint", "Outline", "Shadow", "Vanish"];

    public bool? Toggle(string name) => name switch
    {
        "Bold" => Bold,
        "BoldComplex" => BoldComplex,
        "Italic" => Italic,
        "ItalicComplex" => ItalicComplex,
        "Caps" => Caps,
        "SmallCaps" => SmallCaps,
        "Strike" => Strike,
        "Emboss" => Emboss,
        "Imprint" => Imprint,
        "Outline" => Outline,
        "Shadow" => Shadow,
        "Vanish" => Vanish,
        _ => null,
    };

    public void SetToggle(string name, bool? value)
    {
        switch (name)
        {
            case "Bold": Bold = value; break;
            case "BoldComplex": BoldComplex = value; break;
            case "Italic": Italic = value; break;
            case "ItalicComplex": ItalicComplex = value; break;
            case "Caps": Caps = value; break;
            case "SmallCaps": SmallCaps = value; break;
            case "Strike": Strike = value; break;
            case "Emboss": Emboss = value; break;
            case "Imprint": Imprint = value; break;
            case "Outline": Outline = value; break;
            case "Shadow": Shadow = value; break;
            case "Vanish": Vanish = value; break;
        }
    }

    /// <summary>
    /// Combines the levels of the style hierarchy (ISO/IEC 29500 17.7.2 and 17.7.3): non-toggle properties take the last
    /// level that sets them; a toggle property is the direct formatting's value if it sets one, else true when the
    /// document defaults set it, else the XOR of the levels' values (each level resolved along its basedOn chain).
    /// </summary>
    public static RunFormat Combine(RunFormat defaults, IReadOnlyList<RunFormat> levels, RunFormat? direct)
    {
        var result = defaults.Clone();
        foreach (var level in levels)
            result.Overlay(level);
        if (direct != null)
            result.Overlay(direct);
        foreach (var name in Toggles)
        {
            bool? value;
            if (direct?.Toggle(name) is { } own)
                value = own;
            else if (defaults.Toggle(name) == true)
                value = true;
            else
                value = levels.Aggregate(false, (v, level) => v ^ (level.Toggle(name) ?? false));
            result.SetToggle(name, value);
        }
        return result;
    }

    /// <summary>The properties <paramref name="top"/> sets laid over this format.</summary>
    public void Overlay(RunFormat top)
    {
        OverlayFields(top);
        // A color replaces the one below whole, its theme color, tint and shade (docx/external/powertools/HW010-*:
        // accent1 shaded 7F over defaults of text1 tinted A6 prints 234824, not tinted too).
        if (top.Color != null || top.ThemeColor != null)
            (ThemeColor, ThemeTint, ThemeShade) = (top.ThemeColor, top.ThemeTint, top.ThemeShade);
        // Theme fonts and named fonts of one slot replace each other.
        if (top.Ascii != null && top.AsciiTheme == null) AsciiTheme = null;
        if (top.HAnsi != null && top.HAnsiTheme == null) HAnsiTheme = null;
        if (top.EastAsia != null && top.EastAsiaTheme == null) EastAsiaTheme = null;
        if (top.ComplexScript != null && top.ComplexScriptTheme == null) ComplexScriptTheme = null;
    }

    // Every public field of the format: laid over (one that can be null where the top sets it, a plain value always),
    // compared and hashed by its value (see FormatValues). A field added to the format goes into all three.

    void OverlayFields(RunFormat top)
    {
        Ascii = top.Ascii ?? Ascii;
        HAnsi = top.HAnsi ?? HAnsi;
        EastAsia = top.EastAsia ?? EastAsia;
        ComplexScript = top.ComplexScript ?? ComplexScript;
        AsciiTheme = top.AsciiTheme ?? AsciiTheme;
        HAnsiTheme = top.HAnsiTheme ?? HAnsiTheme;
        EastAsiaTheme = top.EastAsiaTheme ?? EastAsiaTheme;
        ComplexScriptTheme = top.ComplexScriptTheme ?? ComplexScriptTheme;
        Hint = top.Hint ?? Hint;
        Size = top.Size ?? Size;
        SizeComplex = top.SizeComplex ?? SizeComplex;
        Bold = top.Bold ?? Bold;
        BoldComplex = top.BoldComplex ?? BoldComplex;
        Italic = top.Italic ?? Italic;
        ItalicComplex = top.ItalicComplex ?? ItalicComplex;
        Caps = top.Caps ?? Caps;
        SmallCaps = top.SmallCaps ?? SmallCaps;
        Strike = top.Strike ?? Strike;
        Emboss = top.Emboss ?? Emboss;
        Imprint = top.Imprint ?? Imprint;
        Outline = top.Outline ?? Outline;
        Shadow = top.Shadow ?? Shadow;
        Vanish = top.Vanish ?? Vanish;
        DoubleStrike = top.DoubleStrike ?? DoubleStrike;
        SpecVanish = top.SpecVanish ?? SpecVanish;
        WebHidden = top.WebHidden ?? WebHidden;
        RightToLeft = top.RightToLeft ?? RightToLeft;
        UseComplexScript = top.UseComplexScript ?? UseComplexScript;
        NoProof = top.NoProof ?? NoProof;
        Override = top.Override ?? Override;
        Embedding = top.Embedding ?? Embedding;
        Emphasis = top.Emphasis ?? Emphasis;
        CombineBrackets = top.CombineBrackets ?? CombineBrackets;
        CombineLines = top.CombineLines ?? CombineLines;
        AcrossLine = top.AcrossLine ?? AcrossLine;
        AcrossDown = top.AcrossDown ?? AcrossDown;
        Reach = top.Reach ?? Reach;
        Revision = top.Revision ?? Revision;
        Change = top.Change ?? Change;
        Deleted = top.Deleted;
        Color = top.Color ?? Color;
        ThemeColor = top.ThemeColor ?? ThemeColor;
        ThemeTint = top.ThemeTint ?? ThemeTint;
        ThemeShade = top.ThemeShade ?? ThemeShade;
        Underline = top.Underline ?? Underline;
        UnderlineColor = top.UnderlineColor ?? UnderlineColor;
        Overline = top.Overline ?? Overline;
        OverlineColor = top.OverlineColor ?? OverlineColor;
        Border = top.Border ?? Border;
        Highlight = top.Highlight ?? Highlight;
        ShadingPattern = top.ShadingPattern ?? ShadingPattern;
        ShadingColor = top.ShadingColor ?? ShadingColor;
        ShadingFill = top.ShadingFill ?? ShadingFill;
        (VerticalAlign, Script) = top.VerticalAlign != null ? (top.VerticalAlign, top.Script) : (VerticalAlign, Script);
        (Position, Lift) = top.Position != null ? (top.Position, top.Lift) : (Position, Lift);
        Spacing = top.Spacing ?? Spacing;
        Kern = top.Kern ?? Kern;
        Scale = top.Scale ?? Scale;
        FitText = top.FitText ?? FitText;
        FitTextId = top.FitTextId ?? FitTextId;
        Language = top.Language ?? Language;
        LanguageEastAsia = top.LanguageEastAsia ?? LanguageEastAsia;
        LanguageBidi = top.LanguageBidi ?? LanguageBidi;
        Ligatures = top.Ligatures ?? Ligatures;
        NumberForm = top.NumberForm ?? NumberForm;
        NumberSpacing = top.NumberSpacing ?? NumberSpacing;
        StylisticSets = top.StylisticSets ?? StylisticSets;
        ContextualAlternates = top.ContextualAlternates ?? ContextualAlternates;
        Glow = top.Glow ?? Glow;
        TextShadow = top.TextShadow ?? TextShadow;
        Reflection = top.Reflection ?? Reflection;
        TextOutline = top.TextOutline ?? TextOutline;
        TextFill = top.TextFill ?? TextFill;
        Props3D = top.Props3D ?? Props3D;
        Scene3D = top.Scene3D ?? Scene3D;
        Style = top.Style ?? Style;
        Source = top.Source ?? Source;
    }

    /// <summary>Whether another format holds the same values in its public fields (lists by their items).</summary>
    internal bool SameValues(RunFormat other) =>
        FormatValues.Same(Ascii, other.Ascii)
        && FormatValues.Same(HAnsi, other.HAnsi)
        && FormatValues.Same(EastAsia, other.EastAsia)
        && FormatValues.Same(ComplexScript, other.ComplexScript)
        && FormatValues.Same(AsciiTheme, other.AsciiTheme)
        && FormatValues.Same(HAnsiTheme, other.HAnsiTheme)
        && FormatValues.Same(EastAsiaTheme, other.EastAsiaTheme)
        && FormatValues.Same(ComplexScriptTheme, other.ComplexScriptTheme)
        && FormatValues.Same(Hint, other.Hint)
        && FormatValues.Same(Size, other.Size)
        && FormatValues.Same(SizeComplex, other.SizeComplex)
        && FormatValues.Same(Bold, other.Bold)
        && FormatValues.Same(BoldComplex, other.BoldComplex)
        && FormatValues.Same(Italic, other.Italic)
        && FormatValues.Same(ItalicComplex, other.ItalicComplex)
        && FormatValues.Same(Caps, other.Caps)
        && FormatValues.Same(SmallCaps, other.SmallCaps)
        && FormatValues.Same(Strike, other.Strike)
        && FormatValues.Same(Emboss, other.Emboss)
        && FormatValues.Same(Imprint, other.Imprint)
        && FormatValues.Same(Outline, other.Outline)
        && FormatValues.Same(Shadow, other.Shadow)
        && FormatValues.Same(Vanish, other.Vanish)
        && FormatValues.Same(DoubleStrike, other.DoubleStrike)
        && FormatValues.Same(SpecVanish, other.SpecVanish)
        && FormatValues.Same(WebHidden, other.WebHidden)
        && FormatValues.Same(RightToLeft, other.RightToLeft)
        && FormatValues.Same(UseComplexScript, other.UseComplexScript)
        && FormatValues.Same(NoProof, other.NoProof)
        && FormatValues.Same(Override, other.Override)
        && FormatValues.Same(Embedding, other.Embedding)
        && FormatValues.Same(Emphasis, other.Emphasis)
        && FormatValues.Same(CombineBrackets, other.CombineBrackets)
        && FormatValues.Same(CombineLines, other.CombineLines)
        && FormatValues.Same(AcrossLine, other.AcrossLine)
        && AcrossDown == other.AcrossDown
        && Reach == other.Reach
        && FormatValues.Same(Revision, other.Revision)
        && FormatValues.Same(Change, other.Change)
        && FormatValues.Same(Deleted, other.Deleted)
        && FormatValues.Same(Color, other.Color)
        && FormatValues.Same(ThemeColor, other.ThemeColor)
        && FormatValues.Same(ThemeTint, other.ThemeTint)
        && FormatValues.Same(ThemeShade, other.ThemeShade)
        && FormatValues.Same(Underline, other.Underline)
        && FormatValues.Same(UnderlineColor, other.UnderlineColor)
        && FormatValues.Same(Overline, other.Overline)
        && FormatValues.Same(OverlineColor, other.OverlineColor)
        && FormatValues.Same(Border, other.Border)
        && FormatValues.Same(Highlight, other.Highlight)
        && FormatValues.Same(ShadingPattern, other.ShadingPattern)
        && FormatValues.Same(ShadingColor, other.ShadingColor)
        && FormatValues.Same(ShadingFill, other.ShadingFill)
        && FormatValues.Same(VerticalAlign, other.VerticalAlign)
        && FormatValues.Same(Script, other.Script)
        && FormatValues.Same(Position, other.Position)
        && FormatValues.Same(Lift, other.Lift)
        && FormatValues.Same(Spacing, other.Spacing)
        && FormatValues.Same(Kern, other.Kern)
        && FormatValues.Same(Scale, other.Scale)
        && FormatValues.Same(FitText, other.FitText)
        && FormatValues.Same(FitTextId, other.FitTextId)
        && FormatValues.Same(Language, other.Language)
        && FormatValues.Same(LanguageEastAsia, other.LanguageEastAsia)
        && FormatValues.Same(LanguageBidi, other.LanguageBidi)
        && FormatValues.Same(Ligatures, other.Ligatures)
        && FormatValues.Same(NumberForm, other.NumberForm)
        && FormatValues.Same(NumberSpacing, other.NumberSpacing)
        && FormatValues.Same(StylisticSets, other.StylisticSets)
        && FormatValues.Same(ContextualAlternates, other.ContextualAlternates)
        && FormatValues.Same(Glow, other.Glow)
        && FormatValues.Same(TextShadow, other.TextShadow)
        && FormatValues.Same(Reflection, other.Reflection)
        && FormatValues.Same(TextOutline, other.TextOutline)
        && FormatValues.Same(TextFill, other.TextFill)
        && FormatValues.Same(Props3D, other.Props3D)
        && FormatValues.Same(Scene3D, other.Scene3D)
        && FormatValues.Same(Style, other.Style)
        && FormatValues.Same(Source, other.Source);

    /// <summary>A hash of the values of the public fields, as SameValues compares them.</summary>
    internal int ValuesHash()
    {
        var hash = new HashCode();
        hash.Add(Ascii);
        hash.Add(HAnsi);
        hash.Add(EastAsia);
        hash.Add(ComplexScript);
        hash.Add(AsciiTheme);
        hash.Add(HAnsiTheme);
        hash.Add(EastAsiaTheme);
        hash.Add(ComplexScriptTheme);
        hash.Add(Hint);
        hash.Add(Size);
        hash.Add(SizeComplex);
        hash.Add(Bold);
        hash.Add(BoldComplex);
        hash.Add(Italic);
        hash.Add(ItalicComplex);
        hash.Add(Caps);
        hash.Add(SmallCaps);
        hash.Add(Strike);
        hash.Add(Emboss);
        hash.Add(Imprint);
        hash.Add(Outline);
        hash.Add(Shadow);
        hash.Add(Vanish);
        hash.Add(DoubleStrike);
        hash.Add(SpecVanish);
        hash.Add(WebHidden);
        hash.Add(RightToLeft);
        hash.Add(UseComplexScript);
        hash.Add(NoProof);
        hash.Add(Override);
        hash.Add(Embedding);
        hash.Add(Emphasis);
        hash.Add(CombineBrackets);
        hash.Add(CombineLines);
        hash.Add(AcrossLine);
        hash.Add(AcrossDown);
        hash.Add(Reach);
        hash.Add(Revision);
        hash.Add(Change);
        hash.Add(Deleted);
        hash.Add(Color);
        hash.Add(ThemeColor);
        hash.Add(ThemeTint);
        hash.Add(ThemeShade);
        hash.Add(Underline);
        hash.Add(UnderlineColor);
        hash.Add(Overline);
        hash.Add(OverlineColor);
        hash.Add(Border);
        hash.Add(Highlight);
        hash.Add(ShadingPattern);
        hash.Add(ShadingColor);
        hash.Add(ShadingFill);
        hash.Add(VerticalAlign);
        hash.Add(Script);
        hash.Add(Position);
        hash.Add(Lift);
        hash.Add(Spacing);
        hash.Add(Kern);
        hash.Add(Scale);
        hash.Add(FitText);
        hash.Add(FitTextId);
        hash.Add(Language);
        hash.Add(LanguageEastAsia);
        hash.Add(LanguageBidi);
        hash.Add(Ligatures);
        hash.Add(NumberForm);
        hash.Add(NumberSpacing);
        hash.Add(StylisticSets);
        hash.Add(ContextualAlternates);
        hash.Add(Glow);
        hash.Add(TextShadow);
        hash.Add(Reflection);
        hash.Add(TextOutline);
        hash.Add(TextFill);
        hash.Add(Props3D);
        hash.Add(Scene3D);
        hash.Add(Style);
        hash.Add(Source);
        return hash.ToHashCode();
    }
}

/// <summary>
/// How far justified lines of OpenDocument texts give way (measured with LibreOffice): the least width of the spaces between words
/// and the width lines are broken by, as shares of their own; what the letters may move together and apart, as shares of a space; the
/// least and the most width of the letters themselves, as shares of their own; and how wide spaces become before a word is broken rather.
/// </summary>
public sealed record Elasticity(double LeastWord, double Word, double LeastLetter, double MostLetter, double LeastWidth, double MostWidth, double MostWord)
{
    /// <summary>Lines that give way between their words alone, as far as it takes.</summary>
    public static readonly Elasticity None = new(1, 1, 0, 0, 1, 1, 1);

    /// <summary>Reads what the attribute says: seven numbers in percent.</summary>
    public static Elasticity Read(string text)
    {
        var numbers = new double[7];
        var parts = text.Split(' ');
        if (parts.Length != numbers.Length)
            return None;
        for (var k = 0; k < numbers.Length; k++)
        {
            if (!double.TryParse(parts[k], NumberStyles.Float, CultureInfo.InvariantCulture, out numbers[k]))
                return None;
        }
        return new(numbers[0] / 100, numbers[1] / 100, numbers[2] / 100, numbers[3] / 100, numbers[4] / 100, numbers[5] / 100, numbers[6] / 100);
    }

    public override string ToString() =>
        string.Join(' ', new[] { LeastWord, Word, LeastLetter, MostLetter, LeastWidth, MostWidth, MostWord }.Select(v => Math.Round(v * 100, 2).ToString(CultureInfo.InvariantCulture)));
}

/// <summary>
/// How a paragraph of an OpenDocument text breaks words: the fewest letters of a word that is broken, of its part before the hyphen and
/// of that behind it; how many points a line has to leave for it; how many lines may end so one after another (0 where any number may);
/// and whether words in capitals and the last word of the paragraph are broken too.
/// </summary>
public sealed record HyphenRules(int Letters, int Before, int After, double Zone, int Ladder, bool Capitals, bool Last)
{
    /// <summary>What goes for paragraphs that say nothing but that their words are broken.</summary>
    public static readonly HyphenRules Usual = new(5, 2, 2, 0, 0, true, true);

    /// <summary>Reads what the attribute says: five numbers, the zone in twentieths of a point, and what is not broken.</summary>
    public static HyphenRules Read(string text)
    {
        var parts = text.Split(' ');
        var numbers = new int[5];
        for (var k = 0; k < numbers.Length; k++)
        {
            if (k >= parts.Length || !int.TryParse(parts[k], NumberStyles.None, CultureInfo.InvariantCulture, out numbers[k]))
                return Usual;
        }
        return new(numbers[0], numbers[1], numbers[2], numbers[3] / 20.0, numbers[4], !parts.Contains("noCapitals"), !parts.Contains("noLast"));
    }

    public override string ToString() =>
        string.Create(CultureInfo.InvariantCulture, $"{Letters} {Before} {After} {Math.Round(Zone * 20)} {Ladder}{(Capitals ? "" : " noCapitals")}{(Last ? "" : " noLast")}");
}

/// <summary>A tab stop: position from the paragraph's left edge (points), alignment and leader.</summary>
public sealed record TabStop(double Position, string Align, string Leader)
{
    /// <summary>The character a decimal stop aligns, where an OpenDocument text says it itself.</summary>
    public char? Symbol { get; init; }
}

/// <summary>Paragraph formatting as one level of the style hierarchy states it; null until a w:pPr sets it.</summary>
public sealed class ParagraphFormat
{
    public string? Style;

    /// <summary>w:jc: left/start, center, right/end, both, distribute, …</summary>
    public string? Justification;

    /// <summary>w:textDirection of the paragraph (tbRl, btLr, …), which frames turn their text by.</summary>
    public string? TextDirection;

    /// <summary>Indents in points (w:ind): left/start, right/end, first line (positive) or hanging (negative).</summary>
    public double? Left, Right, FirstLine;

    /// <summary>
    /// What the tab stops at equal distances count from in OpenDocument texts, in points, where it is not what the whole text says
    /// (fs:stops, see <see cref="Wml.Own"/>): the indent of a paragraph in a list without the list's.
    /// </summary>
    public double? StopsFrom;

    /// <summary>
    /// Where the inside of the paragraph's box begins, and how wide the box of its label is, in points: said beside its indents where they do
    /// not tell it, in lists of OpenDocument texts (see <see cref="Wml.Own"/>).
    /// </summary>
    internal double? BoxFrom, LabelWidth;

    /// <summary>Indents in hundredths of a character (w:leftChars, w:rightChars, w:firstLineChars; a hanging one negative).</summary>
    public double? LeftChars, RightChars, FirstLineChars;

    /// <summary>
    /// The indents in characters (see <see cref="LeftChars"/>) in points, over those in twips: a first line or hanging
    /// indent in characters of the paragraph's size, a left or right one in characters of the Normal style's, the left
    /// one where the first line begins, so the left edge lies the hanging indent further in; a hanging indent in
    /// characters makes the left one count in characters too; 0 leaves the twips (measured with docx/local/chu-15,
    /// chu-14: of 22 pt text under 10.5 pt Normal leftChars 200 puts the first line 21 pt in and the rest the style's
    /// hanging of 72 pt further, hangingChars 100 hangs 22 pt from a left of 0, firstLineChars 200 indents 44 pt,
    /// leftChars 0 and firstLineChars 0 keep the twips; docx/external/libreoffice/extras-ooxmlexport/tdf167721_chUnits).
    /// </summary>
    public void ApplyCharacterUnits(double normalSize, double ownSize)
    {
        if (FirstLineChars is { } first && first != 0)
            FirstLine = first / 100 * ownSize;
        if (LeftChars is { } left && left != 0 || FirstLineChars is < 0)
            Left = (LeftChars ?? 0) / 100 * normalSize + Math.Max(0, -(FirstLine ?? 0));
        if (RightChars is { } right && right != 0)
            Right = right / 100 * normalSize;
    }

    /// <summary>Space before and after in points; their line-unit (in hundredths of a line) and automatic variants.</summary>
    public double? Before, After;
    public double? BeforeLines, AfterLines;
    public bool? BeforeAuto, AfterAuto;

    /// <summary>
    /// The space before and after in lines in points, over that in twips, whichever of the styles or the paragraph says which: 0 lines leave the
    /// twips (measured in Word's PDFs of 23 paragraphs each: before="600" with beforeLines="100" 12 pt, before="300" over a style of 100 lines
    /// 12 pt, beforeLines="0" over it the 15 pt, in Word 2010's mode too; automatic space goes before both).
    /// </summary>
    /// <param name="line">How high a line counts (<see cref="LineUnit"/>), in points.</param>
    public void ApplyLineUnits(double line)
    {
        if (BeforeLines is { } before && before != 0)
            Before = before / 100 * line;
        if (AfterLines is { } after && after != 0)
            After = after / 100 * line;
    }

    /// <summary>
    /// What a line of <see cref="BeforeLines"/> is in a section, in points: the pitch of its grid (w:docGrid of the types lines, linesAndChars and
    /// snapToChars), in cells and paragraphs that do not snap to it too, 12 points without one, whatever pitch it says (measured as above).
    /// </summary>
    public static double LineUnit(XElement? section) =>
        section.Child("docGrid") is { } grid && grid.Attr("type") is "lines" or "linesAndChars" or "snapToChars" && grid.Twips("linePitch") is > 0 and var pitch ? pitch : 12;

    /// <summary>w:spacing/@line (twips, or 240ths of a line for auto) and @lineRule.</summary>
    public double? Line;
    public string? LineRule;

    /// <summary>
    /// What OpenDocument texts say of lines beyond what Word knows (<see cref="Wml.Own"/>): the space between the lines, in points,
    /// which stands above the first one too; how far the words, the letters and their widths of justified lines may give way; which
    /// words are broken; and whether, where and how a line that ends with a hyphen may end a column ("column", "page", "spread", with
    /// " word" where the word alone moves on).
    /// </summary>
    public double? Leading;
    public Elasticity? Elasticity;
    public HyphenRules? Hyphens;
    public string? HyphenKeep;

    /// <summary>Whether the lines stand on the lines the page keeps for them (style:register-true; see <see cref="Wml.Own"/>).</summary>
    public bool? Register;

    /// <summary>
    /// Whether the paragraph stands in a section of an OpenDocument text whose tab stops hold past the margin: there they do not, what follows a
    /// tab to one ending at the section's edge (see <see cref="Wml.Own"/>).
    /// </summary>
    public bool? Bounded;

    /// <summary>
    /// The stretch of an OpenDocument text the paragraph stands in, each beginning or end of a section beginning another (see <see cref="Wml.Own"/>):
    /// a number greater than nothing within sections of the page's text and a smaller one elsewhere, and whether the paragraph is the first that
    /// stands there.
    /// </summary>
    internal (int Number, bool First)? Stretch;

    /// <summary>The number the paragraph's first line has where lines are numbered, instead of going on (fs:from; 0 for going on).</summary>
    public int? LineNumber;

    public bool? ContextualSpacing, KeepNext, KeepLines, PageBreakBefore, WidowControl, SuppressAutoHyphens, Bidi,
        MirrorIndents, SnapToGrid, SuppressLineNumbers, WordWrap, Kinsoku, OverflowPunctuation, TopLinePunctuation,
        AutoSpaceDE, AutoSpaceDN;

    /// <summary>Tab stops this level adds and the positions it clears (w:tabs/w:tab w:val="clear").</summary>
    public List<TabStop>? Tabs;
    public List<double>? ClearedTabs;

    /// <summary>w:numPr: the numbering instance and level.</summary>
    public string? NumberingId;
    public int? NumberingLevel;

    public XElement? Borders, Shading, Frame;

    /// <summary>The HTML division the paragraph belongs to (w:divId, catalog: paragraph.htmlDivs).</summary>
    public string? DivId;

    /// <summary>How characters of different sizes align vertically in a line (w:textAlignment): top, center, baseline, bottom, auto.</summary>
    public string? TextAlignment;

    public int? OutlineLevel;

    /// <summary>The paragraph's own run properties for its mark (w:pPr/w:rPr).</summary>
    public XElement? MarkProperties;

    public ParagraphFormat Clone()
    {
        var copy = (ParagraphFormat)MemberwiseClone();
        copy.Tabs = Tabs?.ToList();
        copy.ClearedTabs = ClearedTabs?.ToList();
        return copy;
    }

    /// <summary>Lays the properties a w:pPr sets over this format.</summary>
    public void Apply(XElement? pPr)
    {
        if (pPr == null)
            return;
        if (pPr.HasAttributes)
        {
            Leading = pPr.OwnNumber("leading") is { } leading ? leading / 20 : Leading;
            Register = (string?)pPr.Attribute(Wml.Own + "register") is { } register ? register == "1" : Register;
            Bounded = (string?)pPr.Attribute(Wml.Own + "bounded") is { } bounded ? bounded == "1" : Bounded;
            Stretch = pPr.OwnNumber("stretch") is { } stretch ? ((int)stretch, pPr.Attribute(Wml.Own + "first") != null) : Stretch;
            HyphenKeep = (string?)pPr.Attribute(Wml.Own + "hyphenKeep") ?? HyphenKeep;
            Elasticity = (string?)pPr.Attribute(Wml.Own + "elasticity") is { } elastic ? FreeSlate.Docx.Elasticity.Read(elastic) : Elasticity;
            Hyphens = (string?)pPr.Attribute(Wml.Own + "hyphens") is { } broken ? HyphenRules.Read(broken) : Hyphens;
        }
        foreach (var e in pPr.Elements())
        {
            if (e.Name.Namespace != Wml.W)
                continue;
            switch (e.Name.LocalName)
            {
                case "pStyle": Style = e.Val(); break;
                case "jc": Justification = e.Val(); break;
                case "textDirection": TextDirection = e.Val() ?? TextDirection; break;
                case "ind":
                    if ((e.Twips("start") ?? e.Twips("left")) is { } indent)
                        (Left, StopsFrom, BoxFrom, LabelWidth) = (indent, e.OwnNumber("stops") / 20, e.OwnNumber("inside") / 20, e.OwnNumber("label") / 20);
                    Right = e.Twips("end") ?? e.Twips("right") ?? Right;
                    if (e.Twips("hanging") is { } hanging)
                        FirstLine = -hanging;
                    else if (e.Twips("firstLine") is { } first)
                        FirstLine = first;
                    LeftChars = e.Number("startChars") ?? e.Number("leftChars") ?? LeftChars;
                    RightChars = e.Number("endChars") ?? e.Number("rightChars") ?? RightChars;
                    if (e.Number("hangingChars") is { } hangingChars)
                        FirstLineChars = -hangingChars;
                    else if (e.Number("firstLineChars") is { } firstChars)
                        FirstLineChars = firstChars;
                    break;
                case "spacing":
                    Before = e.Twips("before") ?? Before;
                    After = e.Twips("after") ?? After;
                    BeforeLines = e.Number("beforeLines") ?? BeforeLines;
                    AfterLines = e.Number("afterLines") ?? AfterLines;
                    BeforeAuto = e.Attr("beforeAutospacing") is { } ba ? ba is "1" or "true" or "on" : BeforeAuto;
                    AfterAuto = e.Attr("afterAutospacing") is { } aa ? aa is "1" or "true" or "on" : AfterAuto;
                    Line = e.OwnNumber("line") ?? e.Number("line") ?? Line;
                    LineRule = e.Attr("lineRule") ?? (e.Attr("line") != null ? "auto" : LineRule);
                    // A negative line is its size: exactly under auto, at least or no rule, at least under exact
                    // (measured with docx/local/nls-auto, -none, -least, -exact: -360 lines 18 pt apart, exact ones with
                    // their baseline at 0.8 of the line; docx/external/libreoffice/extras-ooxmlexport/
                    // tdf125469_singleSpacing, extras-ooxmlimport/tdf108682).
                    if (Line < 0 && e.Number("line") != null)
                        (Line, LineRule) = (-Line, LineRule == "exact" ? "atLeast" : "exact");
                    break;
                case "contextualSpacing": ContextualSpacing = e.OnOff(); break;
                case "keepNext": KeepNext = e.OnOff(); break;
                case "keepLines": KeepLines = e.OnOff(); break;
                case "pageBreakBefore": PageBreakBefore = e.OnOff(); break;
                case "widowControl": WidowControl = e.OnOff(); break;
                case "suppressAutoHyphens": SuppressAutoHyphens = e.OnOff(); break;
                case "bidi": Bidi = e.OnOff(); break;
                case "mirrorIndents": MirrorIndents = e.OnOff(); break;
                case "snapToGrid": SnapToGrid = e.OnOff(); break;
                case "suppressLineNumbers":
                    SuppressLineNumbers = e.OnOff();
                    LineNumber = (int?)e.Attribute(Wml.Own + "from") ?? LineNumber;
                    break;
                case "divId": DivId = e.Val(); break;
                case "textAlignment": TextAlignment = e.Val(); break;
                case "wordWrap": WordWrap = e.OnOff(); break;
                case "kinsoku": Kinsoku = e.OnOff(); break;
                case "overflowPunct": OverflowPunctuation = e.OnOff(); break;
                case "topLinePunct": TopLinePunctuation = e.OnOff(); break;
                case "autoSpaceDE": AutoSpaceDE = e.OnOff(); break;
                case "autoSpaceDN": AutoSpaceDN = e.OnOff(); break;
                case "tabs":
                    foreach (var tab in e.Elements(Wml.W + "tab"))
                    {
                        var position = tab.Twips("pos") ?? 0;
                        var align = tab.Val() ?? "left";
                        if (align == "clear")
                        {
                            (ClearedTabs ??= []).Add(position);
                            Tabs?.RemoveAll(t => Math.Abs(t.Position - position) < 0.01);
                        }
                        else
                        {
                            Tabs ??= [];
                            Tabs.RemoveAll(t => Math.Abs(t.Position - position) < 0.01);
                            Tabs.Add(new TabStop(position, align, tab.Attr("leader") ?? "none") { Symbol = (string?)tab.Attribute(Wml.Own + "char") is [var symbol, ..] ? symbol : null });
                        }
                    }
                    break;
                case "numPr":
                    NumberingId = e.Child("numId").Val() ?? NumberingId;
                    NumberingLevel = e.Child("ilvl").Number("val") is { } level ? (int)level : NumberingLevel;
                    break;
                case "pBdr": Borders = e; break;
                case "shd": Shading = e; break;
                // A w:framePr without any attribute Word knows makes no frame (measured with docx/local/fe-5, fg-7: one of
                // only fillcolor stands as a paragraph; docx/external/libreoffice/core-ooxml-pass/tdf133457).
                case "framePr" when e.Attributes().Any(a => a.Name.Namespace == Wml.W): Frame = e; break;
                case "outlineLvl": OutlineLevel = e.Number("val") is { } outline ? (int)outline : OutlineLevel; break;
                case "rPr": MarkProperties = e; break;
            }
        }
        // A share of a line's height that Word's 240ths do not hit.
        if (pPr.HasAttributes && pPr.OwnNumber("share") is > 0 and var share)
            Line = share * 2.4;
    }

    /// <summary>The properties <paramref name="top"/> sets laid over this format; tab stops accumulate.</summary>
    public void Overlay(ParagraphFormat top)
    {
        // Tab stops in order already stay as they are where the format laid over sets none.
        var sorted = true;
        for (var k = 1; k < (Tabs?.Count ?? 0); k++)
            sorted &= Tabs![k - 1].Position <= Tabs[k].Position;
        var tabs = top.Tabs is not { Count: > 0 } && top.ClearedTabs is not { Count: > 0 } && sorted ? null : Tabs?.ToList() ?? [];
        // Frame properties override those below them attribute by attribute (measured with docx/external/libreoffice/
        // extras-ooxmlexport/special_styles: a paragraph's w:framePr saying only w:wrap keeps its style's width, height
        // and centering on the page).
        // w:x and w:xAlign are one position, w:y and w:yAlign another: either replaces both (docx/local/framepos: a
        // paragraph's w:x of the page, 0 too, over its style's xAlign right of the margin, its w:y over yAlign bottom;
        // tdf112446_frameStyle).
        var frame = Frame != null && top.Frame != null ? new XElement(Frame) : null;
        foreach (var attribute in top.Frame?.Attributes() ?? [])
        {
            if (frame == null)
                break;
            var other = attribute.Name.LocalName switch { "x" => "xAlign", "xAlign" => "x", "y" => "yAlign", "yAlign" => "y", _ => null };
            if (other != null && attribute.Name.Namespace == Wml.W)
                frame.Attribute(Wml.W + other)?.Remove();
            frame.SetAttributeValue(attribute.Name, attribute.Value);
        }
        OverlayFields(top);
        if (frame != null)
            Frame = frame;
        if (tabs == null)
        {
            if (Tabs is { Count: 0 })
                Tabs = null;
            return;
        }
        foreach (var cleared in top.ClearedTabs ?? [])
            tabs.RemoveAll(t => Math.Abs(t.Position - cleared) < 0.01);
        foreach (var tab in top.Tabs ?? [])
        {
            tabs.RemoveAll(t => Math.Abs(t.Position - tab.Position) < 0.01);
            tabs.Add(tab);
        }
        Tabs = tabs.Count > 0 ? tabs.OrderBy(t => t.Position).ToList() : null;
    }

    // Every public field of the format: laid over (one that can be null where the top sets it, a plain value always),
    // compared and hashed by its value (see FormatValues). A field added to the format goes into all three.

    void OverlayFields(ParagraphFormat top)
    {
        Style = top.Style ?? Style;
        Justification = top.Justification ?? Justification;
        TextDirection = top.TextDirection ?? TextDirection;
        // What the stops count from goes with the left indent.
        (Left, StopsFrom, BoxFrom, LabelWidth) = top.Left != null ? (top.Left, top.StopsFrom, top.BoxFrom, top.LabelWidth) : (Left, StopsFrom, BoxFrom, LabelWidth);
        Right = top.Right ?? Right;
        FirstLine = top.FirstLine ?? FirstLine;
        LeftChars = top.LeftChars ?? LeftChars;
        RightChars = top.RightChars ?? RightChars;
        FirstLineChars = top.FirstLineChars ?? FirstLineChars;
        Before = top.Before ?? Before;
        After = top.After ?? After;
        BeforeLines = top.BeforeLines ?? BeforeLines;
        AfterLines = top.AfterLines ?? AfterLines;
        BeforeAuto = top.BeforeAuto ?? BeforeAuto;
        AfterAuto = top.AfterAuto ?? AfterAuto;
        Line = top.Line ?? Line;
        LineRule = top.LineRule ?? LineRule;
        Leading = top.Leading ?? Leading;
        Elasticity = top.Elasticity ?? Elasticity;
        Hyphens = top.Hyphens ?? Hyphens;
        HyphenKeep = top.HyphenKeep ?? HyphenKeep;
        Register = top.Register ?? Register;
        Bounded = top.Bounded ?? Bounded;
        Stretch = top.Stretch ?? Stretch;
        LineNumber = top.LineNumber ?? LineNumber;
        ContextualSpacing = top.ContextualSpacing ?? ContextualSpacing;
        KeepNext = top.KeepNext ?? KeepNext;
        KeepLines = top.KeepLines ?? KeepLines;
        PageBreakBefore = top.PageBreakBefore ?? PageBreakBefore;
        WidowControl = top.WidowControl ?? WidowControl;
        SuppressAutoHyphens = top.SuppressAutoHyphens ?? SuppressAutoHyphens;
        Bidi = top.Bidi ?? Bidi;
        MirrorIndents = top.MirrorIndents ?? MirrorIndents;
        SnapToGrid = top.SnapToGrid ?? SnapToGrid;
        SuppressLineNumbers = top.SuppressLineNumbers ?? SuppressLineNumbers;
        WordWrap = top.WordWrap ?? WordWrap;
        Kinsoku = top.Kinsoku ?? Kinsoku;
        OverflowPunctuation = top.OverflowPunctuation ?? OverflowPunctuation;
        TopLinePunctuation = top.TopLinePunctuation ?? TopLinePunctuation;
        AutoSpaceDE = top.AutoSpaceDE ?? AutoSpaceDE;
        AutoSpaceDN = top.AutoSpaceDN ?? AutoSpaceDN;
        NumberingId = top.NumberingId ?? NumberingId;
        NumberingLevel = top.NumberingLevel ?? NumberingLevel;
        Borders = top.Borders ?? Borders;
        Shading = top.Shading ?? Shading;
        Frame = top.Frame ?? Frame;
        DivId = top.DivId ?? DivId;
        TextAlignment = top.TextAlignment ?? TextAlignment;
        OutlineLevel = top.OutlineLevel ?? OutlineLevel;
        MarkProperties = top.MarkProperties ?? MarkProperties;
    }

    /// <summary>Whether another format holds the same values in its public fields (lists by their items).</summary>
    internal bool SameValues(ParagraphFormat other) =>
        FormatValues.Same(Style, other.Style)
        && FormatValues.Same(Justification, other.Justification)
        && FormatValues.Same(TextDirection, other.TextDirection)
        && FormatValues.Same(Left, other.Left)
        && FormatValues.Same(StopsFrom, other.StopsFrom)
        && FormatValues.Same(BoxFrom, other.BoxFrom)
        && FormatValues.Same(LabelWidth, other.LabelWidth)
        && FormatValues.Same(Right, other.Right)
        && FormatValues.Same(FirstLine, other.FirstLine)
        && FormatValues.Same(LeftChars, other.LeftChars)
        && FormatValues.Same(RightChars, other.RightChars)
        && FormatValues.Same(FirstLineChars, other.FirstLineChars)
        && FormatValues.Same(Before, other.Before)
        && FormatValues.Same(After, other.After)
        && FormatValues.Same(BeforeLines, other.BeforeLines)
        && FormatValues.Same(AfterLines, other.AfterLines)
        && FormatValues.Same(BeforeAuto, other.BeforeAuto)
        && FormatValues.Same(AfterAuto, other.AfterAuto)
        && FormatValues.Same(Line, other.Line)
        && FormatValues.Same(LineRule, other.LineRule)
        && FormatValues.Same(Leading, other.Leading)
        && FormatValues.Same(Elasticity, other.Elasticity)
        && FormatValues.Same(Hyphens, other.Hyphens)
        && FormatValues.Same(HyphenKeep, other.HyphenKeep)
        && FormatValues.Same(Register, other.Register)
        && Stretch == other.Stretch
        && FormatValues.Same(LineNumber, other.LineNumber)
        && FormatValues.Same(ContextualSpacing, other.ContextualSpacing)
        && FormatValues.Same(KeepNext, other.KeepNext)
        && FormatValues.Same(KeepLines, other.KeepLines)
        && FormatValues.Same(PageBreakBefore, other.PageBreakBefore)
        && FormatValues.Same(WidowControl, other.WidowControl)
        && FormatValues.Same(SuppressAutoHyphens, other.SuppressAutoHyphens)
        && FormatValues.Same(Bidi, other.Bidi)
        && FormatValues.Same(MirrorIndents, other.MirrorIndents)
        && FormatValues.Same(SnapToGrid, other.SnapToGrid)
        && FormatValues.Same(SuppressLineNumbers, other.SuppressLineNumbers)
        && FormatValues.Same(WordWrap, other.WordWrap)
        && FormatValues.Same(Kinsoku, other.Kinsoku)
        && FormatValues.Same(OverflowPunctuation, other.OverflowPunctuation)
        && FormatValues.Same(TopLinePunctuation, other.TopLinePunctuation)
        && FormatValues.Same(AutoSpaceDE, other.AutoSpaceDE)
        && FormatValues.Same(AutoSpaceDN, other.AutoSpaceDN)
        && FormatValues.SameItems(Tabs, other.Tabs)
        && FormatValues.SameItems(ClearedTabs, other.ClearedTabs)
        && FormatValues.Same(NumberingId, other.NumberingId)
        && FormatValues.Same(NumberingLevel, other.NumberingLevel)
        && FormatValues.Same(Borders, other.Borders)
        && FormatValues.Same(Shading, other.Shading)
        && FormatValues.Same(Frame, other.Frame)
        && FormatValues.Same(DivId, other.DivId)
        && FormatValues.Same(TextAlignment, other.TextAlignment)
        && FormatValues.Same(OutlineLevel, other.OutlineLevel)
        && FormatValues.Same(MarkProperties, other.MarkProperties);

    /// <summary>A hash of the values of the public fields, as SameValues compares them.</summary>
    internal int ValuesHash()
    {
        var hash = new HashCode();
        hash.Add(Style);
        hash.Add(Justification);
        hash.Add(TextDirection);
        hash.Add(Left);
        hash.Add(StopsFrom);
        hash.Add(BoxFrom);
        hash.Add(LabelWidth);
        hash.Add(Right);
        hash.Add(FirstLine);
        hash.Add(LeftChars);
        hash.Add(RightChars);
        hash.Add(FirstLineChars);
        hash.Add(Before);
        hash.Add(After);
        hash.Add(BeforeLines);
        hash.Add(AfterLines);
        hash.Add(BeforeAuto);
        hash.Add(AfterAuto);
        hash.Add(Line);
        hash.Add(LineRule);
        hash.Add(Leading);
        hash.Add(Elasticity);
        hash.Add(Hyphens);
        hash.Add(HyphenKeep);
        hash.Add(Register);
        hash.Add(Stretch);
        hash.Add(LineNumber);
        hash.Add(ContextualSpacing);
        hash.Add(KeepNext);
        hash.Add(KeepLines);
        hash.Add(PageBreakBefore);
        hash.Add(WidowControl);
        hash.Add(SuppressAutoHyphens);
        hash.Add(Bidi);
        hash.Add(MirrorIndents);
        hash.Add(SnapToGrid);
        hash.Add(SuppressLineNumbers);
        hash.Add(WordWrap);
        hash.Add(Kinsoku);
        hash.Add(OverflowPunctuation);
        hash.Add(TopLinePunctuation);
        hash.Add(AutoSpaceDE);
        hash.Add(AutoSpaceDN);
        hash.Add(FormatValues.ItemsHash(Tabs));
        hash.Add(FormatValues.ItemsHash(ClearedTabs));
        hash.Add(NumberingId);
        hash.Add(NumberingLevel);
        hash.Add(Borders);
        hash.Add(Shading);
        hash.Add(Frame);
        hash.Add(DivId);
        hash.Add(TextAlignment);
        hash.Add(OutlineLevel);
        hash.Add(MarkProperties);
        return hash.ToHashCode();
    }
}

/// <summary>
/// How formats compare by the values of their fields (see RunFormat.SameValues, ParagraphFormat.SameValues): lists by
/// their items, what else a format holds by reference (elements a style or a run states, arrays) as the reference.
/// </summary>
static class FormatValues
{
    public static bool Same<T>(T a, T b) => EqualityComparer<T>.Default.Equals(a, b);

    public static bool SameItems<TItem>(List<TItem>? a, List<TItem>? b) => a == null ? b == null : b != null && a.SequenceEqual(b);

    /// <summary>A list's items hashed, as SameItems compares them: formats of lists alike in length (tab stops) would else share a hash.</summary>
    public static int ItemsHash<TItem>(List<TItem>? list)
    {
        if (list == null)
            return -1;
        var hash = new HashCode();
        foreach (var item in list)
            hash.Add(item);
        return hash.ToHashCode();
    }
}
