using FreeSlate.Pdf;
using System.Globalization;

namespace FreeSlate;

/// <summary>A class reference with its revision, including references to empty classes.</summary>
public sealed record PdfAttributeClass(string Name,int Revision);

/// <summary>A displayable property of a structure element, in source order.
/// The formatted representation takes precedence over the underlying value.</summary>
public sealed record PdfStructureProperty(string Name,string DisplayValue);

public sealed partial record PdfStructureElement
{
    /// <summary>The current structure revision. This is separate from the generation of the PDF object.</summary>
    public int Revision { get; init; }
    public IReadOnlyList<PdfAttributeClass> AttributeClasses { get; init; } = [];
    /// <summary>User properties for presentation, excluding hidden entries. Technical
    /// inspection of the original values including hidden ones uses Attributes.</summary>
    public IReadOnlyList<PdfStructureProperty> UserProperties { get; init; } = [];
}

public sealed partial class PdfDocument
{
    sealed partial class StructureReader
    {
        readonly Dictionary<Dict,IReadOnlyList<PdfStructureProperty>> propertyLists=[];
        bool checkedPropertyMarker;

        void CheckClassMap()
        {
            if (classMap==null) return;
            foreach (var raw in classMap.Values)
            {
                Charge();
                if (file.Resolve(raw) is not { } target) continue;
                if (target is object?[] items)
                {
                    foreach (var item in items) CheckClass(item);
                }
                else CheckClass(raw);
            }

            void CheckClass(object? entry)
            {
                Charge();
                if (file.Dictionary(entry) is not { } attr || file.Resolve(attr.Get("O")) is not string owner)
                {
                    Error("structure.classMap","A class map value must contain attribute objects with an owner.",
                        modern ? "14.7.6.2" : "14.7.5.2");
                    return;
                }
                CheckAttributeObject(attr,owner);
            }
        }

        // ISO 32000-2, Table 356. An NSO identifier corresponding to
        // a standard owner uses the same keys, validation and precedence.
        static bool StandardOwnerName(string? name) => name is
            "Layout" or "List" or "PrintField" or "Table" or "Artifact" or "XML-1.00" or
            "HTML-3.20" or "HTML-4.01" or "HTML-5.00" or "OEB-1.00" or "RTF-1.05" or
            "CSS-1" or "CSS-2" or "CSS-3" or "RDFa-1.10" or "ARIA-1.1";

        string? AttributeNamespace(Dict item,string owner) =>
            owner=="NSO" && file.Dictionary(item.Get("NS")) is { } space ? Decode(space.Get("NS")) : null;

        string AttributeOwner(string owner,string? name) =>
            modern && owner=="NSO" && StandardOwnerName(name) ? name! : owner;

        readonly HashSet<Dict> checkedAttributes=[];
        void CheckAttributeObject(Dict item,string owner)
        {
            if (!checkedAttributes.Add(item)) return;
            if (owner=="NSO" && (!modern || item.Get("NS") is not Reference ||
                file.Dictionary(item.Get("NS")) is not { Stream:null } ns ||
                file.Resolve(ns.Get("NS")) is not byte[]))
                Error("structure.ownerNamespace","A namespace owner requires an indirect namespace dictionary.",
                    modern ? "14.7.6.1" : "14.7.5.1");
            if (modern && owner!="NSO" && file.Resolve(item.Get("NS"))!=null)
                Error("structure.ownerNamespace","Only the NSO attribute owner permits an NS entry.","14.7.6.1");
            CheckStandardAttributes(item,AttributeOwner(owner,AttributeNamespace(item,owner)));
            if (owner=="UserProperties") UserProperties(item);
        }

        // ISO 32000-1 14.7.5.4 and ISO 32000-2 14.7.6.4. The value
        // can be an arbitrary PDF object. Preserve it in Attributes. A
        // display uses only explicitly formatted or scalar properties.
        IReadOnlyList<PdfStructureProperty> UserProperties(Dict item)
        {
            if (propertyLists.TryGetValue(item,out var known)) return known;
            string section=modern ? "14.7.6.4" : "14.7.5.4";
            var visible=new List<PdfStructureProperty>();
            void Invalid(string detail) => Error("structure.userProperty",detail,section);
            if (file.Resolve(item.Get("P")) is not object?[] entries)
            {
                Invalid("P must be an array of user property dictionaries.");
                return propertyLists[item]=[];
            }
            if (file.Validating && entries.Length>0 && !checkedPropertyMarker)
            {
                checkedPropertyMarker=true;
                if (file.Resolve(file.Dictionary(file.Catalog.Get("MarkInfo"))?.Get("UserProperties")) is not true)
                    Error("structure.userMarker","MarkInfo must declare UserProperties when the document contains them.",section);
            }
            string DecodeProperty(byte[] bytes,int? number)
            {
                if (!file.Validating) return Decode(bytes);
                if ((textBudget-=bytes.Length)<0) throw new InvalidDataException("PDF structure text limit.");
                return file.CheckedText(bytes,owner:number ?? diagnosticObject);
            }
            foreach (var raw in entries)
            {
                Charge();
                if (file.Resolve(raw) is not Dict { Stream:null } property ||
                    file.Resolve(property.Get("N")) is not byte[] key || file.Resolve(property.Get("V")) is not { } value)
                {
                    Invalid("Each user property requires a text name N and a value V.");
                    continue;
                }
                object? hidden=file.Resolve(property.Get("H")), formatted=file.Resolve(property.Get("F"));
                if (hidden is not (null or bool) || formatted is not (null or byte[]))
                {
                    Invalid("User property H must be boolean and F must be a text string.");
                    continue;
                }
                if (hidden is true && !file.Validating) continue;
                string name=DecodeProperty(key,property.Number);
                string? display=formatted is byte[] data ? DecodeProperty(data,property.Number) : value switch
                {
                    byte[] text => DecodeProperty(text,property.Number),
                    double n => n.ToString("R",CultureInfo.InvariantCulture),
                    bool flag => flag ? "true" : "false",
                    _ => null
                };
                if (hidden is not true && display!=null) visible.Add(new(name,display));
            }
            return propertyLists[item]=visible.AsReadOnly();
        }
    }
}
