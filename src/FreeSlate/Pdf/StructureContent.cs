using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

// Validation-only reverse links. Numbered content belongs to the page
// (all its streams together) or to a separate form/appearance stream.
// The page of use matters even for shared resources.
readonly record struct StructureScope(bool Linked,bool Replacement,bool Artifact,Dict? IllustrationOwner=null,
    StructureContent.LineCheck? Lines=null,StructureContent.BoxCheck? Bounds=null);

sealed class StructureContent(PdfFile file,bool tagged,Dictionary<int,object?[]> parentSlots,
    Dictionary<int,Dict> owners)
{
    internal sealed record Entry(Dict Page,int? Parent,bool Replacement,bool Artifact,string? Role,string? SourceRole)
    {
        public bool Seen;
        public int LogicalIndex;
        public bool Illustration;
        public LineCheck? Lines;
        public BoxCheck? Bounds;
    }

    // Empty placeholders and entirely nonpainting sequences have no
    // visual bounds. Report each affected ancestor once on actual use.
    internal sealed class BoxCheck(int? owner,BoxCheck? enclosing)
    {
        readonly int? number=owner;
        readonly BoxCheck? parent=enclosing;
        bool reported;

        public void Paint(PdfFile source)
        {
            for (BoxCheck? here=this;here!=null && !here.reported;here=here.parent)
            {
                here.reported=true;
                source.ContentViolation("14.8.5.4.3","structure.singlePageBounds",
                    "A single-page Figure or Table in a tagged PDF 1.7 document requires a layout BBox.",
                    here.number);
            }
        }
    }

    // Different baselines are evidence for review. A shifted label
    // alone does not establish a line break.
    internal sealed class LineCheck(string kind,int? parent)
    {
        double x,y,axisX,axisY,height;
        bool warned,advanced,confirmed;

        internal void Advance() => advanced=height>0;

        internal void Observe(PdfFile source,Html.Matrix transform,double size,bool vertical)
        {
            if (confirmed) return;
            var (a,b,c,d,e,f)=transform;
            var (dx,dy)=vertical ? (c,d) : (a,b);
            double length=double.Hypot(dx,dy);
            if (!(length>0)) return;
            dx/=length;
            dy/=length;
            double em=Math.Abs((vertical ? dx*b-dy*a : dx*d-dy*c)*size);
            if (!(em>0 && double.IsFinite(em))) return;
            double delta=Math.Abs(dx*(f-y)-dy*(e-x));
            if (height>0 && Math.Abs(dx*axisX+dy*axisY)>.99)
            {
                bool link=kind=="Link";
                string clause=link ? source.Version=="2.0" ? "14.8.4.7.3" : "14.8.4.4.2" :
                    source.Version=="2.0" ? "14.8.4.7.4" : "14.8.4.4.4";
                string message=link ?
                    "Use one Link reference and QuadPoints for the active regions of a label spanning multiple lines." :
                    "Keep a ruby assembly and each component on a single line.";
                if (advanced && delta>.001*Math.Max(height,em))
                {
                    confirmed=true;
                    source.ContentViolation(clause,link ? "structure.wrappedLink" : "structure.rubyLines",message,parent);
                }
                else if (!warned && delta>.75*Math.Max(height,em))
                {
                    warned=true;
                    source.Diagnostics?.Advise(link ? "WrappedLink" : "RubyLine",message,parent,clause);
                }
            }
            advanced=false;
            (x,y,axisX,axisY,height)=(e,f,dx,dy,em);
        }
    }

    readonly Dictionary<(Dict Owner,int? Id,Dict Page),Entry> entries = [];
    readonly Dictionary<(Dict Owner,int? Id),int?> firstParents = [];
    readonly Dictionary<Dict,bool> structuredForms = [];
    readonly Dictionary<Dict,List<Entry>> expected = [];
    readonly HashSet<(Dict,int?)> unexpected = [];
    readonly HashSet<Dict> unicodeErrors = [];
    bool warnedPrivateUse, warnedUnmapped;
    readonly Dictionary<(Dict,Dict),int> previous = [];
    bool warnedOrder;
    bool modern => file.Version == "2.0";

    public void Add(Dict owner,int? id,Entry entry)
    {
        if (!entries.TryAdd((owner,id,entry.Page),entry)) return;
        firstParents.TryAdd((owner,id),entry.Parent);
        if (id.HasValue && owner != entry.Page && file.Name(owner.Get("Subtype")) == "Form")
            structuredForms.TryAdd(owner,false);
        if (!expected.TryGetValue(entry.Page,out var items)) expected[entry.Page] = items = [];
        entry.LogicalIndex = items.Count;
        items.Add(entry);
    }

    public void Finish(Dict page)
    {
        if (!expected.TryGetValue(page,out var items)) return;
        foreach (var item in items)
            if (!item.Seen) file.ContentViolation(modern ? "14.7.5" : "14.7.4","structure.itemMissing",
                "The referenced content item was not found on its stated page.",item.Parent);
    }

    public StructureScope Span(StructureScope outer,Dict page,Dict stream,string tag,Dict? properties,bool inText)
    {
        if (file.Resolve(properties?.Get("MCID")) is double n && n >= 0 && n <= int.MaxValue && n == (int)n)
        {
            // The structure type comes from the MCID binding after role
            // mapping. The marked-content tag alone can be arbitrary.
            if (entries.TryGetValue((stream,(int)n,page),out var item))
            {
                if (modern && tagged && (tag == "Artifact" || outer.Artifact) && !item.Artifact)
                    file.ContentViolation("14.8.2.2.1","structure.artifactRole",
                        "Include a marked artifact through an Artifact structure element.",item.Parent);
                if (item.SourceRole != null && item.SourceRole != tag && item.Role != tag)
                    file.Diagnostics?.Advise("StructureMarkRole","Consider using the associated structure type as the marked-content tag.",
                        item.Parent,modern ? "14.7.5.3" : "14.7.4.2");
                if (inText && tagged && item.Illustration)
                    file.ContentViolation(modern ? "14.8.4.8.5" : "14.8.4.5","structure.illustrationText",
                        "An illustration starts inside a text object.",item.Parent);
            }
            // EC3 issue 470 removes this restriction for PDF 2.0 formulas.
            outer = Visit(outer,page,stream,(int)n);
        }
        return new(outer.Linked,outer.Replacement ||
            ((tag == "Span" || modern && tag == "Artifact") && (file.Resolve(properties?.Get("ActualText")) is byte[] ||
                               file.Resolve(properties?.Get("Alt")) is byte[])),
            outer.Artifact || tag == "Artifact",outer.IllustrationOwner,
            outer.Lines,outer.Bounds);
    }

    public StructureScope Visit(StructureScope outer,Dict page,Dict owner,int? id = null)
    {
        if (id == null && structuredForms.TryGetValue(owner,out bool invoked))
        {
            if (invoked)
                file.ContentViolation(modern ? "14.7.5.3" : "14.7.4.2","structure.reusedForm",
                    "For a reused form, associate the individual Do invocations instead of its internal sequences.",owner.Number);
            structuredForms[owner] = true;
        }
        if (!entries.TryGetValue((owner,id,page),out var item))
        {
            if (firstParents.TryGetValue((owner,id),out var parent))
            {
                file.ContentViolation(modern ? "14.7.5" : "14.7.4","structure.itemPage",
                    "The content item was encountered on another page.",parent);
                return outer;
            }
            var reference = file.Resolve(owner.Get(id == null ? "StructParent" : "StructParents"));
            // EC3 issue 308 also allows a null slot for an actual MCID
            // that does not represent a structure item.
            if (modern && id is int slot && file.IntegerValue(reference) &&
                reference is double key && parentSlots.TryGetValue((int)key,out var slots) &&
                (uint)slot < slots.Length && file.Resolve(slots[slot]) == null)
            {
                if (!owners.TryAdd((int)key,owner) && owners[(int)key] != owner)
                    file.ContentViolation("14.7.5.5","structure.parentKey","Different objects share a parent tree key.",owner.Number);
                return outer;
            }
            if ((id != null && tagged || reference != null) &&
                unexpected.Add((owner,id)))
            {
                if (unexpected.Count > 1_000_000) throw new InvalidDataException("Structure item limit.");
                file.ContentViolation(modern ? "14.7.5.5" : "14.7.4.4","structure.unlinked",
                    "No structure element refers to this content item.",owner.Number);
            }
            return outer;
        }
        // Compare first occurrences in one content program only. Annotation
        // appearances and reusable form programs have separate sequences.
        if (modern && tagged && id.HasValue && !item.Seen && !item.Artifact && !warnedOrder)
        {
            if (previous.TryGetValue((page,owner),out int before) && item.LogicalIndex < before)
            {
                warnedOrder = true;
                file.Diagnostics?.Advise("TaggedOrder",
                    "Align painting and logical order where visual overlap and reading order permit.",
                    page.Number,"14.8.2.5.1");
            }
            previous[(page,owner)] = item.LogicalIndex;
        }
        var bounds=item.Bounds;
        if (id==null && bounds!=null)
        {
            // 14.8.2.2.1, PDF 1.7. A linked annotation joins real page
            // content only with a normal appearance and the Hidden bit
            // clear. A link's hit rectangle alone has no visible extent.
            if (!modern && owner.Stream==null && (file.Name(owner.Get("Type"))=="Annot" ||
                owner.ContainsKey("Rect") && owner.ContainsKey("Subtype")) &&
                (((int)file.Num(owner.Get("F"))&2)!=0 ||
                 file.Dictionary(file.Dictionary(owner.Get("AP"))?.Get("N")) is not ({ Stream:not null } or { Count:>0 })))
                bounds=null;
            bounds?.Paint(file);
        }
        item.Seen = true;
        if (outer.Linked) file.ContentViolation(modern ? "14.7.5.2" : "14.7.4.1","structure.itemNested",
            "A structure content item cannot contain another structure content item.",item.Parent);
        return new(true,outer.Replacement || item.Replacement,outer.Artifact || item.Artifact,
            !modern && tagged && item.Illustration && id.HasValue ? owner : outer.IllustrationOwner,
            item.Lines ?? outer.Lines,bounds ?? outer.Bounds);
    }

    public void Letter(StructureScope scope,Dict page,PdfUnicodeSource source,string text)
    {
        if (!tagged) return;
        if (source is PdfUnicodeSource.ToUnicode or PdfUnicodeSource.GlyphName or
            PdfUnicodeSource.CharacterCollection or PdfUnicodeSource.Generated)
        {
            if (modern && !warnedPrivateUse && (text.Length != 1 || text[0] >= 0xe000))
                foreach (var rune in text.EnumerateRunes())
                    if (rune.Value >= 0xe000 && Rune.GetUnicodeCategory(rune) == UnicodeCategory.PrivateUse)
                    {
                        warnedPrivateUse = true;
                        file.Diagnostics?.Advise("TaggedPrivateUse",
                            "Prefer a standard Unicode value when one is available.",page.Number,"14.8.2.6.1");
                        break;
                    }
            return;
        }
        if (modern && (!scope.Linked || scope.Replacement))
        {
            if (!warnedUnmapped)
            {
                warnedUnmapped = true;
                file.Diagnostics?.Advise("TaggedUnicode",
                    "Map character codes to Unicode even outside required tagged text.",page.Number,"14.8.2.6.1");
            }
            return;
        }
        if (unicodeErrors.Add(page))
            file.ContentViolation(modern ? "14.8.2.6.1" : "14.8.2.4.2","structure.unicode",
                "Tagged character lacks a required Unicode mapping.",page.Number);
    }
}

sealed partial class PdfFile
{
    internal StructureContent? StructureItems { get; set; }
}

sealed partial class Interpreter
{
    StructureScope structureScope;
}
