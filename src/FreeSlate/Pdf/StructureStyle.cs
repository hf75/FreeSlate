namespace FreeSlate;

/// <summary>Resolved presentation attributes of one node of a tagged
/// document. The original, local values remain available on Element.</summary>
public sealed partial class PdfStructureStyle
{
    internal static string? StandardOwner(string key) => key switch
    {
        "Placement" or "WritingMode" or "BackgroundColor" or "BorderColor" or "BorderStyle" or "BorderThickness" or
        "Padding" or "Color" or "SpaceBefore" or "SpaceAfter" or "StartIndent" or "EndIndent" or "TextIndent" or
        "TextAlign" or "BBox" or "Width" or "Height" or "BlockAlign" or "InlineAlign" or "TBorderStyle" or
        "TPadding" or "BaselineShift" or "LineHeight" or "TextPosition" or "TextDecorationColor" or
        "TextDecorationThickness" or "TextDecorationType" or "RubyAlign" or "RubyPosition" or
        "GlyphOrientationVertical" or "ColumnCount" or "ColumnGap" or "ColumnWidths" => "Layout",
        "ListNumbering" or "ContinuedList" or "ContinuedFrom" => "List",
        "Role" or "Desc" or "checked" or "Checked" => "PrintField",
        "ColSpan" or "RowSpan" or "Scope" or "Headers" or "Summary" or "Short" => "Table",
        "Type" or "Subtype" => "Artifact",
        _ => null
    };

    internal static string Clause(string key,string owner) => StandardOwner(key) switch
    {
        "List" => "14.8.5.5",
        "PrintField" => "14.8.5.6",
        "Table" => "14.8.5.7",
        "Artifact" => "14.8.5.8",
        _ => key switch
        {
            "BBox" when owner=="Artifact" => "14.8.5.8",
            "SpaceBefore" or "SpaceAfter" or "StartIndent" or "EndIndent" or "TextIndent" or
                "TextAlign" or "BBox" or "Width" or "Height" or "BlockAlign" or "InlineAlign" or "TBorderStyle" or
                "TPadding" => "14.8.5.4.3",
            "BaselineShift" or "LineHeight" or "TextPosition" or "TextDecorationColor" or
                "TextDecorationThickness" or "TextDecorationType" or "RubyAlign" or "RubyPosition" or
                "GlyphOrientationVertical" => "14.8.5.4.4",
            "ColumnCount" or "ColumnGap" or "ColumnWidths" => "14.8.5.4.7",
            _ => "14.8.5.4.2"
        }
    };

    internal static bool Numbering(string value,bool modern) => value is "None" or "Disc" or "Circle" or
        "Square" or "Decimal" or "UpperRoman" or "LowerRoman" or "UpperAlpha" or "LowerAlpha" ||
        modern && value is "Ordered" or "Unordered" or "Description";

    public PdfStructureElement Element { get; }
    public string Category { get; }
    public string? Placement { get; }
    public PdfWritingMode WritingMode { get; }
    public double BaselineShift { get; }
    public bool IsFloat => Placement is "Before" or "Start" or "End";
    public bool IsInline => Category == "Inline";
    public bool IsIllustration => Element.IsStandard && Element.Role is "Figure" or "Formula" or "Form";
    public bool IsCell => Element.IsStandard && Element.Role is "TD" or "TH";
    public bool IsContent => Element.MarkedContentId != null || Element.ObjectReference != null;
    public string? Format { get; }
    public int Depth { get; }
    internal PdfStructureStyle? Parent { get; }
    internal bool Modern { get; }
    internal PdfStructureStyle? RubyAssembly { get; }
    readonly bool insideBlock;
    readonly PdfStructureAttribute? writingMode;
    readonly Dictionary<string,PdfStructureAttribute>? values;

    internal PdfStructureStyle(PdfStructureElement element,PdfStructureStyle? parent,bool modern,string? format)
    {
        Parent = parent;
        Depth = parent == null ? 0 : parent.Depth+1;
        Element = element;
        Modern = modern;
        Format = format;
        foreach (var a in element.Attributes)
        {
            if (Priority(a) == 0) continue;
            values ??= new(StringComparer.Ordinal);
            if (!values.TryGetValue(a.Name,out var old) || Priority(a) >= Priority(old))
                values[a.Name] = a;
        }

        string role = element.Role;
        RubyAssembly=parent?.RubyAssembly ?? (element.IsStandard && role=="Ruby" ? this : null);
        // Table 370 permits an inline L in the PDF 2.0 structure
        // namespace. The legacy list in Table 334 remains a block.
        bool flexible = modern && element.IsStandard && (role is "Link" or "Annot" or "Form" or "Figure" or
            "Formula" or "Artifact" or "FENote" || role=="L" && element.Namespace==PdfStructureElement.Pdf2Namespace);
        bool inBlock = parent?.insideBlock == true;
        string category = IsContent ? "Inline" : !element.IsStandard ? "Inline" : role switch
        {
            "Document" or "DocumentFragment" or "Part" or "Sect" or "Art" or "Div" or "BlockQuote" or "TOC" or
                "TOCI" or "Index" or "NonStruct" or "Private" or "Aside" => "Group",
            "TR" or "TH" or "TD" or "THead" or "TBody" or "TFoot" => "TablePart",
            "Caption" => modern ? "Block" : "Group",
            "H" or "P" or "Table" or "Title" => "Block",
            "L" when !flexible => "Block",
            "LI" or "LBody" => modern ? "ListPart" : "Block",
            "Lbl" when !modern => "Block",
            _ when element.IsNumberedHeading => "Block",
            _ when flexible && !inBlock => "Block",
            _ => "Inline"
        };
        // EC3 issue 188. Resolve context before deciding the default
        // placement of a role which can be a block or inline element.
        if (values?.GetValueOrDefault("Placement") is {NameValue:true, Value:string requested} &&
            requested is "Block" or "Inline" or "Before" or "Start" or "End")
        {
            Placement = requested;
            if (requested!="Inline") category="Block";
            else if (flexible) category="Inline";
        }
        else Placement = category is "Block" or "Inline" ? category : null;
        Category = category;
        insideBlock = category is "Block" or "Inline" || inBlock;
        // Keep the inherited mode with the style, so constructing every style
        // in a chain does constant work per node.
        writingMode = values?.GetValueOrDefault("WritingMode") ?? parent?.writingMode;
        WritingMode = writingMode is {NameValue:true,Value:string mode} && PdfWritingMode.Valid(mode,modern)
            ? new PdfWritingMode(mode) : default;
        double shift = IsIllustration && Placement is not ("Inline" or "Start" or "End") ? 0 : Number("BaselineShift");
        BaselineShift = (parent?.BaselineShift ?? 0)+shift;
    }

    int Priority(PdfStructureAttribute a)
    {
        // Resolve A against C within each owner first. A selected
        // export owner then outranks the corresponding standard owner.
        string? standard = StandardOwner(a.Name);
        bool match = Format != null && a.Owner is not ("Layout" or "List" or "Table" or "Artifact" or "PrintField" or "UserProperties")
            && (a.Owner=="NSO" ? a.Namespace : a.Owner) == Format;
        if (!match && a.Owner!=standard && !(a.Name=="BBox" && a.Owner=="Artifact" && Element.Role=="Artifact")) return 0;
        return (a.ClassName==null ? 2 : 1)+(match ? 2 : 0);
    }

    bool Inherits(string key) => key switch
    {
        "WritingMode" or "BorderColor" or "BorderThickness" or "Color" or "StartIndent" or "EndIndent" or
        "TextIndent" or "TextAlign" or "BlockAlign" or "InlineAlign" or "TBorderStyle" or "TPadding" or
        "TextPosition" or "TextDecorationColor" or "TextDecorationThickness" or "RubyAlign" or
        "RubyPosition" or "GlyphOrientationVertical" or "ListNumbering" => true,
        "LineHeight" => Category!="Block" || Parent?.insideBlock!=true,
        "TextDecorationType" => IsInline,
        _ => false
    };

    /// <summary>Winning original attribute, including its owner, class and
    /// revision. A null result denotes a default or an unspecified value.</summary>
    public PdfStructureAttribute? Source(string name)
    {
        if (name == "WritingMode") return writingMode;
        for (PdfStructureStyle? item=this;item!=null;item=item.Parent)
        {
            if (item.values != null && item.values.TryGetValue(name,out var found)) return found;
            if (!item.Inherits(name)) break;
        }
        return null;
    }

    /// <summary>Value after class resolution, inheritance and fixed
    /// defaults. Content-dependent defaults, such as a font colour, may
    /// remain unset until actual content metrics are available.</summary>
    public object? Value(string name)
    {
        if (name=="Placement") return Placement;
        if (name=="WritingMode") return WritingMode.Name;
        if (name=="ListNumbering") return Source(name) is { NameValue:true, Value:string style } &&
            Numbering(style,Modern) ? style : "None";
        if (Source(name) is { } source) return source.Value;
        return name switch
        {
            "BorderStyle" when IsCell => Value("TBorderStyle"),
            "Padding" when IsCell => Value("TPadding"),
            "BorderColor" or "TextDecorationColor" => Value("Color"),
            "BorderStyle" or "TBorderStyle" or "TextDecorationType" => "None",
            "BorderThickness" or "Padding" or "TPadding" or "SpaceBefore" or "SpaceAfter" or
            "StartIndent" or "EndIndent" or "TextIndent" or "BaselineShift" => 0d,
            "LineHeight" => "Normal",
            "TextPosition" when Modern => "Normal",
            "TextAlign" or "InlineAlign" => "Start",
            "BlockAlign" or "RubyPosition" => "Before",
            "RubyAlign" => "Distribute",
            "Width" or "Height" or "GlyphOrientationVertical" => "Auto",
            "RowSpan" or "ColSpan" or "ColumnCount" => 1d,
            "ContinuedList" when Modern => false,
            _ => null
        };
    }

    internal double FirstLineIndent => Element.IsStandard &&
        (Element.IsNumberedHeading || Element.Role is "P" or "H" or "LI" or "TH" or "TD" or "Title" or "FENote")
        ? Number("TextIndent") : 0;
    internal double Number(string key,double fallback=0) => Value(key) is double d && double.IsFinite(d) ? d : fallback;
    internal int Count(string key) => Number(key) is >=1 and <=int.MaxValue and var value && value==(int)value ? (int)value : 1;
}

public sealed partial class PdfDocument
{
    /// <summary>Preorder including implicit inline content. A format owner
    /// name or namespace URI opts into that export format's overrides.</summary>
    public IEnumerable<PdfStructureStyle> StructureStyles(string? format=null)
    {
        var roots = ExportedStructure.Roots;
        bool modern = file.Version=="2.0";
        PdfStructureStyle? current = null;
        foreach (var (position,leaving) in WalkStructure(roots, item => item.IsStandard && item.Role=="Private"))
        {
            if (leaving) { current = current!.Parent; continue; }
            current = new PdfStructureStyle(position.Element,current,modern,format);
            yield return current;
        }
    }
}
