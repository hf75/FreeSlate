using System.Xml.Linq;

namespace FreeSlate.Pdf;

sealed partial class WordWriter
{
    static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    static XElement Told(string name,string value) => new(M+name,new XAttribute(M+"val",value));

    // Within a line of text Word makes the letters of a fraction smaller, also if the size of an argument (22.1.2.6) asks for more, and puts beside a sum what belongs above and
    // below it (measured). There it only takes what looks like that.
    static bool Level(List<FlowMath> parts) => parts.TrueForAll(p => p is not ({ Kind:FlowMathKind.Fraction, Large:true } or { Kind:FlowMathKind.Sum, Large:true }) && Array.TrueForAll(p.Parts,Level));

    // 22.1.2.78. In a paragraph of its own it is as large as it can be.
    static void Display(XElement formula,PdfTextAlignment alignment) =>
        formula.ReplaceWith(new XElement(M+"oMathPara",new XElement(M+"oMathParaPr",Told("jc",alignment switch { PdfTextAlignment.Center => "center", PdfTextAlignment.Right => "right", _ => "left" })),new XElement(formula)));

    // 22.1.2.77. A formula as Word has it, in the only font that Word takes for them.
    XElement Equation(List<FlowMath> tree,double size,FlowLook look,FlowLook style)
    {
        var usual = look with { Font = "Cambria Math", Size = size, Italic = false, Bold = false, Script = 0, Spacing = 0, Wide = 100, Target = null };
        return new(M+"oMath",Parts(tree));

        IEnumerable<XElement> Parts(List<FlowMath> parts) => parts.Select(Made);

        XElement? Look(bool slanted) => Letters(usual with { Italic = slanted },style);

        XElement More(string name,params object?[] said) => new(M+name,said,new XElement(M+"ctrlPr",Look(true)));

        XElement Part(string name,List<FlowMath> own) => new(M+name,Parts(own));

        XElement Made(FlowMath part)
        {
            var parts = part.Parts;
            switch (part.Kind)
            {
                case FlowMathKind.Fraction: return new(M+"f",More("fPr"),Part("num",parts[0]),Part("den",parts[1]));
                case FlowMathKind.Root: return new(M+"rad",More("radPr",parts[0].Count == 0 ? Told("degHide","1") : null),Part("deg",parts[0]),Part("e",parts[1]));
                case FlowMathKind.Brackets: return new(M+"d",More("dPr",Told("begChr",part.Text[..1]),Told("endChr",part.Text[1..])),Part("e",parts[0]));
                case FlowMathKind.Sum:
                    return new(M+"nary",More("naryPr",Told("chr",part.Text),Told("limLoc",part.Large ? "undOvr" : "subSup"),parts[0].Count == 0 ? Told("subHide","1") : null,parts[1].Count == 0 ? Told("supHide","1") : null),
                        Part("sub",parts[0]),Part("sup",parts[1]),Part("e",parts[2]));
                case FlowMathKind.Limit: return new(M+"limLow",More("limLowPr"),Part("e",parts[0]),Part("lim",parts[1]));
                case FlowMathKind.Scripts when parts[2].Count == 0: return new(M+"sSub",More("sSubPr"),Part("e",parts[0]),Part("sub",parts[1]));
                case FlowMathKind.Scripts when parts[1].Count == 0: return new(M+"sSup",More("sSupPr"),Part("e",parts[0]),Part("sup",parts[2]));
                case FlowMathKind.Scripts: return new(M+"sSubSup",More("sSubSupPr"),Part("e",parts[0]),Part("sub",parts[1]),Part("sup",parts[2]));
                default:
                    bool letters = part.Text.Any(char.IsLetter);
                    return new(M+"r",letters && part.Upright ? new XElement(M+"rPr",Told("sty","p")) : null,Look(letters && !part.Upright),
                        new XElement(M+"t",part.Text.Contains(' ') ? new XAttribute(XNamespace.Xml+"space","preserve") : null,part.Text));
            }
        }
    }
}
