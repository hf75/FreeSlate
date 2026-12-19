using System.Globalization;
using FreeSlate.Text;

namespace FreeSlate;

/// <summary>A fallback label is supplied only when no authored Lbl exists.</summary>
public sealed record PdfStructureListItem(int? ObjectNumber,int Number,string? FallbackLabel,
    IReadOnlyList<int?> Labels,IReadOnlyList<int?> Bodies);

/// <summary>One list and its direct items. A nested list in an LBody
/// starts an independent hierarchy, even if its style is inherited.</summary>
public sealed record PdfStructureList(int? ObjectNumber,string? IdHex,int? ParentList,int Level,string Numbering,
    bool Ordered,int? ContinuedFrom,int FirstNumber,IReadOnlyList<PdfStructureListItem> Items);

public sealed partial class PdfDocument
{
    /// <summary>Resolve list continuation and display labels in structural
    /// order. An alphabet provider can supply a locale-specific alphabet.</summary>
    public IReadOnlyList<PdfStructureList> StructureLists(string? format=null,Func<string,string?>? alphabet=null)
    {
        var roots=ExportedStructure.Roots;
        return Lists(roots,file.Version=="2.0",format,alphabet,null);
    }

    static IReadOnlyList<PdfStructureList> Lists(IEnumerable<PdfStructureElement> roots,bool modern,string? format,
        Func<string,string?>? alphabet,Action<int?,string,string>? error)
    {
        var result=new List<PdfStructureList>();
        var levels=new Dictionary<PdfStructureStyle,PdfStructureList>();
        var previous=new Dictionary<(PdfStructureStyle? Document,int Depth),PdfStructureList>();
        var ids=new Dictionary<string,PdfStructureList>(StringComparer.Ordinal);
        long characters=16_000_000;
        var documents = new Stack<PdfStructureStyle>();
        PdfStructureStyle? current = null;
        foreach (var (position,leaving) in WalkStructure(roots,item =>
            item.MarkedContentId != null || item.ObjectReference != null ||
            item.IsStandard && item.Role is "Artifact" or "Private"))
        {
            var node = position.Element;
            bool document = node.IsStandard && node.Role is "Document" or "DocumentFragment";
            if (leaving)
            {
                if (document) documents.Pop();
                current = current!.Parent;
                continue;
            }
            current = new PdfStructureStyle(node,current,modern,format);
            if (document) documents.Push(current);
            if (node.IsStandard && node.Role == "L") Register(current,documents.Count == 0 ? null : documents.Peek());
        }
        return result.AsReadOnly();

        void Register(PdfStructureStyle style,PdfStructureStyle? document)
        {
            var node=style.Element;
            var parent=style.Parent;
            while (parent?.Element is {IsStandard:true,Role:"Div" or "NonStruct"}) parent=parent.Parent;
            var container=parent==null ? null : levels.GetValueOrDefault(parent);
            var position=(document,style.Depth);
            string numbering=(string)style.Value("ListNumbering")!;
            bool ordered=numbering is "Ordered" or "Decimal" or "UpperRoman" or "LowerRoman" or "UpperAlpha" or "LowerAlpha";
            PdfStructureList? prior=null;
            if (modern && style.Value("ContinuedFrom") is string id)
            {
                if (!ids.TryGetValue(id,out prior))
                    error?.Invoke(node.ObjectNumber,"listReference","ContinuedFrom must identify a previous list.");
            }
            else if (modern && style.Value("ContinuedList") is true && !previous.TryGetValue(position,out prior))
                error?.Invoke(node.ObjectNumber,"listReference","There is no previous list at this level.");
            int first=prior==null ? 1 : checked(prior.FirstNumber+prior.Items.Count);
            var items=new List<PdfStructureListItem>();
            foreach (var child in style.Contents("Div").Where(c=>c.Element.Role=="LI"))
            {
                var parts=child.Contents("Div").ToArray();
                var labels=parts.Where(c=>c.Element.Role=="Lbl").Select(c=>c.Element.ObjectNumber).ToArray();
                var bodies=parts.Where(c=>c.Element.Role=="LBody").Select(c=>c.Element.ObjectNumber).ToArray();
                int index=checked(first+items.Count);
                var fallback=labels.Length==0 && error==null ? ListLabel(numbering,index,child.Element.Language,alphabet) : null;
                if ((characters-=fallback?.Length ?? 0)<0) throw new InvalidDataException("Structure list text limit.");
                items.Add(new(child.Element.ObjectNumber,index,fallback,labels,bodies));
            }
            var list=new PdfStructureList(node.ObjectNumber,node.IdHex,container?.ObjectNumber,(container?.Level ?? 0)+1,
                numbering,ordered,prior?.ObjectNumber,first,items.AsReadOnly());
            levels.Add(style,list);
            previous[position]=list;
            if (node.IdHex is { } key) ids.TryAdd(key,list);
            result.Add(list);
        }
    }

    static string? ListLabel(string numbering,int index,string language,Func<string,string?>? alphabet)
    {
        switch (numbering)
        {
            case "Disc": return "\u2022";
            case "Circle": return "\u25cb";
            case "Square": return "\u25a0";
            case "Decimal": return index.ToString(CultureInfo.InvariantCulture);
            case "UpperRoman": case "LowerRoman":
                return AutoNumbering.Format(numbering=="UpperRoman" ? "romanUcPeriod" : "romanLcPeriod",index)[..^1];
            case "UpperAlpha": case "LowerAlpha":
                string letters=alphabet?.Invoke(language) ?? ListAlphabet(language);
                if (letters.Length is <2 or >4096) return null;
                var runes=letters.EnumerateRunes().ToArray();
                if (runes.Length<2) return null;
                string result="";
                while (index>0)
                {
                    index--;
                    result=runes[index%runes.Length].ToString()+result;
                    index/=runes.Length;
                }
                if (numbering=="UpperAlpha") return result;
                if (language.Split('-')[0].ToLowerInvariant() is "tr" or "az") result=result.Replace('I','ı').Replace('İ','i');
                return result.ToLowerInvariant();
            default: return null;
        }
    }

    // Alphabetic markers follow the prevailing Lang. A script subtag
    // disambiguates languages commonly written in more than one script.
    static string ListAlphabet(string language)
    {
        var tag=language.ToLowerInvariant().Split('-');
        const string latin="ABCDEFGHIJKLMNOPQRSTUVWXYZ";
        if (tag.Contains("latn") && tag[0]=="sr") return "ABCČĆDĐEFGHIJKLMNOPRSŠTUVZŽ";
        if (tag.Contains("latn") && tag[0] is "ru" or "ar" or "he" or "el") return latin;
        return tag[0] switch
        {
            "ar" => "ابتثجحخدذرزسشصضطظعغفقكلمنهوي",
            "he" or "iw" => "אבגדהוזחטיכלמנסעפצקרשת",
            "el" => "ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ",
            "ru" => "АБВГДЕЁЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЫЬЭЮЯ",
            "uk" => "АБВГҐДЕЄЖЗИІЇЙКЛМНОПРСТУФХЦЧШЩЬЮЯ",
            "sr" => "АБВГДЂЕЖЗИЈКЛЉМНЊОПРСТЋУФХЦЧЏШ",
            "tr" => "ABCÇDEFGĞHIİJKLMNOÖPRSŞTUÜVYZ",
            "az" => "ABCÇDEƏFGĞHXIİJKQLMNOÖPRSŞTUÜVYZ",
            "es" => "ABCDEFGHIJKLMNÑOPQRSTUVWXYZ",
            "da" or "nb" or "nn" or "no" => latin+"ÆØÅ",
            "sv" or "fi" => latin+"ÅÄÖ",
            "pl" => "AĄBCĆDEĘFGHIJKLŁMNŃOÓPRSŚTUWYZŹŻ",
            _ => latin
        };
    }

    sealed partial class StructureReader
    {
        void CheckListLinks()
        {
            if (!modern || !elements.Values.Any(e=>e.IsStandard && e.Role=="L" &&
                e.Attributes.Any(a=>a.Owner=="List" && a.Name is "ContinuedFrom" or "ContinuedList"))) return;
            _=Lists(result.Roots,modern,null,null,(owner,code,description)=>
            {
                diagnosticObject=owner;
                Error("structure."+code,description,"14.8.5.5");
            });
        }
    }
}
