using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class StructureReader
    {
        // Check the PDF object types before converting names and text to
        // strings. Attributes are tested once, even for an unused class.
        void CheckStandardAttributes(Dict source,string owner)
        {
            if (owner is not ("Layout" or "Table" or "List" or "Artifact" or "PrintField")) return;
            foreach (var (key,raw) in source)
            {
                Charge();
                if (key is "O" or "NS" || file.Resolve(raw) is not { } value) continue;
                string? expected = PdfStructureStyle.StandardOwner(key);
                if (expected is null) continue;
                string clause = PdfStructureStyle.Clause(key,owner);
                if (expected != owner && !(key == "BBox" && owner == "Artifact"))
                {
                    Error("structure.attributeOwner",$"The {key} attribute cannot be defined by {owner}.",clause);
                    continue;
                }
                bool valid = owner switch
                {
                    "List" => key switch
                    {
                        "ListNumbering" => value is string name && PdfStructureStyle.Numbering(name,modern),
                        "ContinuedList" => modern && value is bool,
                        "ContinuedFrom" => modern && value is byte[],
                        _ => true
                    },
                    "Table" => key switch
                    {
                        "RowSpan" or "ColSpan" => file.IntegerValue(value,1),
                        "Headers" => value is object?[] ids && ids.All(id => file.Resolve(id) is byte[]),
                        "Scope" => value is "Row" or "Column" or "Both",
                        "Summary" or "Short" => (modern || key=="Summary") && value is byte[],
                        _ => true
                    },
                    "Artifact" => modern && (key switch
                    {
                        "Type" => value is "Pagination" or "Layout" or "Page" or "Inline",
                        "Subtype" => value is string { Length:>0 },
                        "BBox" => FourNumbers(value),
                        _ => true
                    }),
                    "Layout" => LayoutValue(key,value),
                    _ => true   // PrintField is checked in the element context.
                };
                if (!valid)
                    Error("structure.attributeValue",$"Invalid {owner} attribute {key} for this PDF edition.",clause);
                else if (owner=="Table" && key is "Summary" or "Short" && value is byte[] text)
                    file.CheckedText(text,owner:diagnosticObject);
            }
        }

        bool FourNumbers(object? raw) => raw is object?[] {Length:4} box && box.All(x => file.Resolve(x) is double);

        bool LayoutValue(string key,object value)
        {
            bool Rgb(object? o) => o is object?[] {Length:3} rgb &&
                rgb.All(x => file.Resolve(x) is double n && n is >=0 and <=1);
            static bool Border(object? o) => o is "None" or "Hidden" or "Dotted" or "Dashed" or
                "Solid" or "Double" or "Groove" or "Ridge" or "Inset" or "Outset";
            bool Edges(Func<object?,bool> valid) => value is object?[] {Length:4} edges &&
                edges.All(x => file.Resolve(x) is not { } item || valid(item));

            return key switch
            {
                "Placement" => value is "Block" or "Inline" or "Before" or "Start" or "End",
                "WritingMode" => value is string mode && PdfWritingMode.Valid(mode,modern),
                "Color" or "BackgroundColor" or "TextDecorationColor" => Rgb(value),
                "BorderColor" => Rgb(value) || Edges(Rgb),
                "BorderStyle" or "TBorderStyle" => Border(value) || Edges(Border),
                "BorderThickness" => value is double d && d >= 0 || Edges(v => v is double x && x >= 0),
                "Padding" => value is double || FourNumbers(value),
                "TPadding" => file.IsInteger(value) || FourNumbers(value),
                "SpaceBefore" or "SpaceAfter" or "StartIndent" or "EndIndent" or
                    "TextIndent" or "BaselineShift" => value is double,
                "TextAlign" => value is "Start" or "Center" or "End" or "Justify",
                "BBox" => FourNumbers(value),
                "Width" or "Height" => value is double or "Auto",
                "BlockAlign" => value is "Before" or "Middle" or "After" or "Justify",
                "InlineAlign" => value is "Start" or "Center" or "End",
                "LineHeight" => value is double or "Normal" or "Auto",
                "TextPosition" => modern && value is "Sup" or "Sub" or "Normal",
                "TextDecorationThickness" => value is double number && number >= 0,
                "TextDecorationType" => value is "None" or "Underline" or "Overline" or "LineThrough",
                "RubyAlign" => value is "Start" or "Center" or "End" or "Justify" or "Distribute",
                "RubyPosition" => value is "Before" or "After" or "Warichu" or "Inline",
                // EC3 issue 152 requires an integer in the second edition.
                "GlyphOrientationVertical" => value is "Auto" || value is double angle &&
                    angle is >= -180 and <= 360 && angle%90 == 0 && (!modern || file.IsInteger(value)),
                "ColumnCount" => file.IntegerValue(value,1),
                "ColumnGap" or "ColumnWidths" => value is double ||
                    value is object?[] {Length:>0} widths && widths.All(x => file.Resolve(x) is double),
                _ => true
            };
        }

        void CheckAttributeContext(PdfStructureElement node,PdfStructureStyle local)
        {
            if (!node.IsStandard) return;
            if (!modern && node.Role=="L" &&
                local.Value("ListNumbering") is "Decimal" or "LowerAlpha" or "UpperAlpha" or "LowerRoman" or "UpperRoman" &&
                node.Children.Any(c=>c.IsStandard && c.Role=="LI" &&
                    !c.Children.Any(label=>label.IsStandard && label.Role=="Lbl")))
                file.Diagnostics?.Advise("StructureListLabels",
                    "Provide explicit labels for numbered items so that reuse does not require automatic numbering.",
                    node.ObjectNumber,"14.8.5.5");
            if (modern && node.Children.Count>1 && node.Children.Count(c=>c.PrintField?.Role=="rb")>1)
            {
                PdfStructureStyle? group=local;
                while (group!=null && !(group.Element.IsStandard && group.Element.Role=="Part")) group=group.Parent;
                if (group==null)
                    file.Diagnostics?.Advise("PrintFieldPart",
                        "Consider grouping related printed radio buttons and their label in a Part element.",
                        node.ObjectNumber,"14.8.5.6");
            }
            if (node.Attributes.Count==0) return;
            string role = node.Role;
            bool illustration=role is "Figure" or "Form" or "Formula";
            foreach (var item in node.Attributes)
            {
                bool applies = (item.Owner,item.Name) switch
                {
                    // Inheritable entries may propagate through a role
                    // that makes no direct use of the value. Only local
                    // layout entries have a usage restriction here.
                    ("Layout","SpaceBefore" or "SpaceAfter") => local.Category=="Block",
                    ("Layout","Width" or "Height") => illustration || role is "Table" or "TH" or "TD",
                    ("Layout","BaselineShift") => local.Category is "Inline" or "Block",
                    ("Layout","TextDecorationType") when !modern => local.Category is "Inline" or "Block",
                    ("Layout","ColumnCount" or "ColumnWidths" or "ColumnGap") =>
                        role is "Art" or "Sect" or "Div" || modern && role is "Document" or "DocumentFragment" or
                            "Part" or "BlockQuote" or "TOC" or "TOCI" or "Index" or "NonStruct" or "Private" or "Aside",
                    ("List","ListNumbering" or "ContinuedList" or "ContinuedFrom") => role=="L",
                    ("Table","Summary") => role=="Table",
                    ("Table","Scope") when !modern => role=="TH",
                    ("Table","ColSpan" or "RowSpan" or "Headers") when !modern => role is "TH" or "TD",
                    ("Artifact", "Type" or "Subtype" or "BBox") => role=="Artifact",
                    _ => true
                };
                if (!applies)
                    Error("structure.attributeElement",$"The {item.Name} attribute does not apply to a {role} element.",
                        PdfStructureStyle.Clause(item.Name,item.Owner));
            }
            if (modern && role=="Artifact" &&
                local.Source("Subtype") is { Owner:"Artifact", NameValue:true, Value:string subtype })
            {
                if (local.Value("Type") is not ("Pagination" or "Inline"))
                    file.Diagnostics?.Advise("StructureArtifactType",
                        "Use a structure artifact subtype with Pagination or Inline.",
                        node.ObjectNumber,"14.8.5.8");
                if (subtype is not ("Header" or "Footer" or "Watermark" or "PageNum" or "Bates" or "LineNum" or "Redaction") &&
                    PdfDeveloperRegistry.Classify(subtype,true) is not ("Second" or "Third"))
                    file.Diagnostics?.Advise("StructureArtifactSubtype",
                        "Check the developer naming convention for an additional structure artifact subtype.",
                        node.ObjectNumber,"14.8.5.8");
            }
            if (!illustration) return;
            var placement = node.Attributes.FirstOrDefault(a => a.Owner=="Layout" && a.Name=="Placement")?.Value;
            string? required = placement switch { "Block" => "Height", "Inline" => "Width", _ => null };
            if (required != null && !node.Attributes.Any(a => a.Owner=="Layout" && a.Name==required && a.Value is double))
                Error("structure.illustrationExtent",$"An illustration with Placement {placement} needs a numeric {required}.","14.8.5.4.6");
        }
    }
}
