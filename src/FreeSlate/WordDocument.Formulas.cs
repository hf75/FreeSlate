using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate;

public sealed partial class WordDocument
{
    /// <summary>
    /// The saved results of the text's formula fields ({ = SUM(ABOVE) }, { = A1*B1 \# "0.00" }) set to what they come to with the numbers
    /// their cells and bookmarks have now, as Word does where somebody updates its fields (F9; it does not of itself): in the regional
    /// settings' notation (the culture the document was opened with), in the order of the text and again where one reads another. A formula
    /// Word would answer with an error keeps its result. One change for all, none where all are so; returns whether one was made.
    /// </summary>
    public bool RefreshFormulas()
    {
        Read();
        var stale = new FormulaFields(blocks, context.Culture, WholeInstruction).Calculate();
        if (stale.Count == 0)
            return false;
        Change(stale[0].Top, stale[^1].Top, (stretch, _) => TextEdits.Results(stretch, [.. stale.Select(f => (f.Element, f.Now))]));
        return true;
    }

    /// <summary>A field's instruction with the results of the fields within it in their places; null where the element is no field.</summary>
    static string? WholeInstruction(XElement element)
    {
        if (element.Name.LocalName == "fldSimple")
            return (string?)element.Attributes().FirstOrDefault(a => a.Name.LocalName == "instr");
        static string? Type(XElement e) => e.Name.LocalName == "fldChar" ? (string?)e.Attributes().FirstOrDefault(a => a.Name.LocalName == "fldCharType") : null;
        if (Type(element) != "begin" || element.Ancestors().FirstOrDefault(a => a.Name.LocalName == "p") is not { } holder)
            return null;
        var text = new StringBuilder();
        // Of each field open the innermost last, whether its result has begun.
        var open = new List<bool>();
        foreach (var e in holder.Descendants().SkipWhile(e => e != element))
        {
            switch (Type(e))
            {
                case "begin":
                    open.Add(false);
                    break;
                case "separate" when open.Count == 1:
                    return text.ToString();
                case "separate" when open.Count > 1:
                    open[^1] = true;
                    break;
                case "end":
                    open.RemoveAt(open.Count - 1);
                    if (open.Count == 0)
                        return text.ToString();
                    break;
                case null when e.Name.LocalName == "instrText" && open.Count == 1 || e.Name.LocalName == "t" && open.Count > 1 && open.Skip(1).All(o => o):
                    text.Append(e.Value);
                    break;
            }
        }
        return text.ToString();
    }
}
