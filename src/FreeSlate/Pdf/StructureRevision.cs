using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One already painted, page-level BDC sequence. Page is one-based,
/// MarkedContentId is local to the page's combined contents.</summary>
public sealed record PdfStructurePageMark(int Page,int MarkedContentId);

/// <summary>Supply one scalar typed value. Format is the optional presentation
/// string. Hidden values remain encoded in the PDF.</summary>
public sealed record PdfUserPropertyEdit(string Name)
{
    public string? Text { get; init; }
    public double? Number { get; init; }
    public bool? Flag { get; init; }
    public string? Format { get; init; }
    public bool Hidden { get; init; }
}

/// <summary>Change one indirect structure element. Unspecified fields are
/// retained. An empty string is an explicit text value. PageMarks appends
/// references in the supplied order. UserProperties replaces the displayed
/// and hidden property list, leaving earlier revisions in the original file.</summary>
public sealed record PdfStructureEdit(int Element)
{
    public string? Title { get; init; }
    public string? Language { get; init; }
    public string? AlternateText { get; init; }
    public string? ActualText { get; init; }
    public string? Expansion { get; init; }
    public string? Phoneme { get; init; }
    public string? PhoneticAlphabet { get; init; }
    public IReadOnlyList<PdfStructurePageMark>? PageMarks { get; init; }
    /// <summary>Wrap selected direct page marks of a tagged PDF 1.4–1.7 NonStruct element.</summary>
    public IReadOnlyList<PdfStructureMarkWrapper>? WrapMarks { get; init; }
    /// <summary>Retag specified page marks as artifacts, excluding them from this legacy group.</summary>
    public IReadOnlyList<PdfStructureArtifact>? ArtifactMarks { get; init; }
    public IReadOnlyList<PdfUserPropertyEdit>? UserProperties { get; init; }
    /// <summary>Explicit layout BBox in default user space. Requires a
    /// single-page structure element with identifiable content.</summary>
    public PdfPageRectangle? LayoutBounds { get; init; }

    internal bool Empty => !ChangesElement && UserProperties == null && LayoutBounds == null;
    internal bool ChangesElement => Title != null || Language != null || AlternateText != null ||
        ActualText != null || Expansion != null || Phoneme != null || PhoneticAlphabet != null ||
        PageMarks is { Count:>0 } || WrapMarks is { Count:>0 } || ArtifactMarks is { Count:>0 };
}

public sealed partial class PdfDocument
{
    sealed partial class StructureReader
    {
        internal static bool MayAddContent(PdfStructureElement item,bool tagged)
        {
            if (item.Namespace == PdfStructureElement.Pdf2Namespace)
                return Allows(item.IsNumberedHeading ? "Hn" : item.Role,"content");
            return !tagged || item.Namespace == PdfStructureElement.DefaultNamespace && item.Role is not
                ("Document" or "Part" or "Art" or "Sect" or "Div" or "BlockQuote" or
                 "Caption" or "TOC" or "TOCI" or "Index" or "NonStruct" or "Private");
        }
    }

    void BuildStructureChanges(ObjectPlan plan,IReadOnlyList<PdfStructureEdit> edits,string target,DateTime utc,CancellationToken token)
    {
        RequireDocumentChange();
        if (string.CompareOrdinal(target,"1.3") < 0 ||
            file.Dictionary(file.Catalog.Get("StructTreeRoot")) is not { Stream:null } root ||
            file.Name(root.Get("Type")) != "StructTreeRoot")
            throw new InvalidDataException("Structure editing requires an existing PDF structure hierarchy.");
        var changed = new HashSet<int>();
        var pagesToBind = new Dictionary<int,Dictionary<int,MarkAssignment>>();
        var propertyEdits = new HashSet<int>();
        bool declareProperties = false;
        var moving=edits.Where(e=>e!=null && (e.PageMarks is { Count:>0 } || e.WrapMarks is { Count:>0 } ||
            e.ArtifactMarks is { Count:>0 })).Select(e=>e.Element).ToHashSet();
        long bytes = 16_000_000;
        int work = 1_000_000;

        byte[] TextValue(string value)
        {
            if (value.Length > bytes) throw new InvalidDataException("PDF structure text limit.");
            var text = PdfFile.TextBytes(value);
            if ((bytes -= text.Length) < 0) throw new InvalidDataException("PDF structure text limit.");
            return text;
        }

        // A single dictionary, a direct array and an indirect array all use
        // the same append path. Never modify a shared array in place.
        List<object?> Existing(Dict owner,string key)
        {
            var raw = owner.Get(key);
            var current = file.Resolve(raw);
            if (current == null) return [];
            if (current is not object?[] items) return [raw];
            if ((work -= items.Length) < 0) throw new InvalidDataException("PDF structure edit limit.");
            return [..items];
        }

        foreach (var edit in edits)
        {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(edit);
            if (edit.Empty) continue;
            if (--work < 0 || !changed.Add(edit.Element) ||
                !Tagged.Objects.TryGetValue(edit.Element,out var item) || item.Source is not { Stream:null } d)
                throw new ArgumentException("Expected a distinct indirect structure element for each edit.");
            var patch = plan.Patch(d);
            int revision = item.Revision;
            if (file.Resolve(d.Get("R")) is { } number && !file.IntegerValue(number))
                throw new InvalidDataException("Invalid structure revision.");
            // 14.7.5.3 (1.7), 14.7.6.3 (2.0). Signal changes to the element
            // without deleting other owners' data. PDF 2.0 retains an existing
            // revision system but does not introduce the deprecated entry.
            if (edit.ChangesElement && (target != "2.0" || file.Resolve(d.Get("R")) != null))
            {
                if (revision == int.MaxValue) throw new InvalidDataException("Structure revision limit.");
                patch["R"] = ++revision;
            }
            if (edit.Language is { Length:>0 } language && !PdfLanguage.Valid(language))
                throw new ArgumentException("Expected a language tag or an empty string.");
            if ((edit.Language != null || edit.ActualText != null) && string.CompareOrdinal(target,"1.4") < 0 ||
                edit.Expansion != null && string.CompareOrdinal(target,"1.5") < 0 ||
                edit.UserProperties != null && string.CompareOrdinal(target,"1.6") < 0 ||
                (edit.Phoneme != null || edit.PhoneticAlphabet != null) && target != "2.0")
                throw new NotSupportedException("The selected structure entry requires a later PDF version.");

            void TextEntry(string key,string? value)
            {
                if (value != null) patch[key] = TextValue(value);
            }
            TextEntry("T",edit.Title);
            TextEntry("Lang",edit.Language);
            TextEntry("Alt",edit.AlternateText);
            TextEntry("ActualText",edit.ActualText);
            TextEntry("E",edit.Expansion);
            TextEntry("Phoneme",edit.Phoneme);
            if (edit.PhoneticAlphabet is { } alphabet)
            {
                if (alphabet.Length == 0 || alphabet.Any(c => c == 0 || c > 255))
                    throw new ArgumentException("Expected a phonetic alphabet name.");
                patch["PhoneticAlphabet"] = alphabet;
            }

            if (edit.UserProperties is { } values)
            {
                if ((work -= values.Count) < 0) throw new InvalidDataException("PDF property edit limit.");
                var list = new List<Dict>();
                foreach (var value in values)
                {
                    token.ThrowIfCancellationRequested();
                    if (value?.Name == null || (value.Text == null ? 0 : 1) + (value.Number.HasValue ? 1 : 0) +
                        (value.Flag.HasValue ? 1 : 0) != 1 || value.Number is double n && !double.IsFinite(n))
                        throw new ArgumentException("Each user property needs a name and a single value.");
                    var property = new Dict { ["N"] = TextValue(value.Name) };
                    property["V"] = value.Text != null ? TextValue(value.Text) :
                        value.Number is double numeric ? numeric : value.Flag!.Value;
                    if (value.Format != null) property["F"] = TextValue(value.Format);
                    if (value.Hidden) property["H"] = true;
                    list.Add(property);
                }
                // Preserve other owners and their revisions. Keep the
                // position of the original property object when replacing it.
                var old = Existing(d,"A");
                var attributes = new List<object?>();
                var props = new Dict { ["O"]="UserProperties" };
                int insertion = -1;
                for (int i=0; i<old.Count; i++)
                {
                    if (file.Dictionary(old[i]) is not { } attr || file.Name(attr.Get("O")) != "UserProperties")
                    {
                        attributes.Add(old[i]);
                        continue;
                    }
                    if (attr.Stream != null) throw new InvalidDataException("Expected a user property dictionary.");
                    if (insertion < 0) insertion = attributes.Count;
                    foreach (var (key,value) in attr)
                        if (key is not ("O" or "P")) props[key] = value;
                    if (i+1 < old.Count && file.Resolve(old[i+1]) is double) i++;
                }
                // A direct empty list masks inherited properties. Without
                // classes a removal can restore the original singleton A form.
                if (list.Count != 0 || props.Count > 1 || file.Resolve(d.Get("C")) != null)
                {
                    props["P"] = list.ToArray();
                    if (insertion < 0) insertion = attributes.Count;
                    attributes.Insert(insertion,props);
                    if (revision != 0) attributes.Insert(insertion+1,revision);
                }
                if (attributes.Count == 2 && file.Resolve(attributes[1]) is 0.0) attributes.RemoveAt(1);
                patch["A"] = attributes.Count switch { 0 => null, 1 => attributes[0], _ => attributes.ToArray() };
                propertyEdits.Add(edit.Element);
                declareProperties |= list.Count != 0;
            }

            if (edit.LayoutBounds is { } bounds)
            {
                if (StructureExtent(item,moving,ref work,token)==null)
                    throw new ArgumentException("Expected unambiguous single-page content for layout bounds.");
                var attributes=Existing(patch.ContainsKey("A") ? patch : d,"A");
                patch["A"]=WithLayoutBounds(attributes,bounds,revision,target);
            }

            if (edit.WrapMarks is { Count:>0 } || edit.ArtifactMarks is { Count:>0 })
            {
                var wrappers=edit.WrapMarks ?? [];
                var artifacts=edit.ArtifactMarks ?? [];
                if ((work-=wrappers.Count)<0 || (work-=artifacts.Count)<0 || edit.PageMarks is { Count:>0 })
                    throw new ArgumentException("Expected bounded structure repairs without new page marks.");
                var kids=Existing(d,"K");
                RepairLegacyMarks(plan,root,target,item,d,kids,wrappers,artifacts,pagesToBind,TextValue,token);
                patch["K"]=kids.Count switch
                {
                    0=>null,
                    1 when file.Resolve(d.Get("K")) is not object?[]=>kids[0],
                    _=>kids.ToArray()
                };
            }

            if (edit.PageMarks is { Count:>0 } marks)
            {
                if ((work -= marks.Count) < 0 || !StructureReader.MayAddContent(item,IsTagged))
                    throw new ArgumentException("Cannot attach page content to this element.");
                var kids = Existing(d,"K");
                foreach (var mark in marks)
                {
                    token.ThrowIfCancellationRequested();
                    if (mark == null || mark.Page < 1 || mark.Page > pages.Count || mark.MarkedContentId < 0)
                        throw new ArgumentException("Expected a page and a nonnegative MCID.");
                    if (!pagesToBind.TryGetValue(mark.Page,out var byId))
                        pagesToBind.Add(mark.Page,byId=[]);
                    if (!byId.TryAdd(mark.MarkedContentId,new(file.ReferenceTo(d))))
                        throw new ArgumentException("A page MCID can be assigned only once.");
                    kids.Add(new Dict { ["Type"]="MCR", ["Pg"]=file.ReferenceTo(pages[mark.Page-1].Page),
                        ["MCID"]=mark.MarkedContentId });
                }
                patch["K"] = kids.ToArray();
            }
        }
        if (propertyEdits.Count != 0)
        {
            bool UserData(object? entry) => file.Dictionary(entry) is { } attributes &&
                file.Name(attributes.Get("O")) == "UserProperties" &&
                file.Resolve(attributes.Get("P")) is object?[] { Length:>0 };
            if (!declareProperties && file.Dictionary(root.Get("ClassMap")) is { } classes)
                declareProperties = classes.Values.Any(entry => file.Resolve(entry) is object?[] group
                    ? group.Any(UserData) : UserData(entry));
            if (!declareProperties)
                declareProperties = WalkStructure(Tagged.Roots).Any(step => !step.Leaving &&
                    !propertyEdits.Contains(step.Position.Element.ObjectNumber ?? -1) &&
                    step.Position.Element.Attributes.Any(a => a.Owner=="UserProperties" &&
                        a.Name=="P" && a.Value is object?[] { Length:>0 }));
            var info = file.Resolve(file.Catalog.Get("MarkInfo"));
            if (info is not (null or Dict { Stream:null })) throw new InvalidDataException("Invalid MarkInfo.");
            if ((file.Resolve((info as Dict)?.Get("UserProperties")) is true) != declareProperties)
            {
                if (info is Dict { Number:not null } indirect) plan.Patch(indirect)["UserProperties"] = declareProperties;
                else
                {
                    var copy = ObjectPlan.Copy(info as Dict);
                    copy["UserProperties"] = declareProperties;
                    plan.Patch(file.Catalog)["MarkInfo"] = copy;
                }
            }
        }
        if (pagesToBind.Count > 0) BindPageMarks(plan,root,pagesToBind,utc,token);
    }

    void BindPageMarks(ObjectPlan plan,Dict root,Dictionary<int,Dictionary<int,MarkAssignment>> assignments,
        DateTime utc,CancellationToken token)
    {
        var old = file.Resolve(root.Get("ParentTree"));
        if (old is not (null or Dict { Stream:null })) throw new InvalidDataException("Invalid structure parent tree.");
        var entries = new Dictionary<int,object>();
        int last = -1;
        foreach (var (key,raw) in Pairs(old,"Nums",rawValues:true))
        {
            token.ThrowIfCancellationRequested();
            if (key is not double k || !file.IntegerValue(key) || raw == null || !entries.TryAdd((int)k,raw))
                throw new InvalidDataException("Invalid or duplicate parent index.");
            last = Math.Max(last,(int)k);
        }
        long next = (long)last+1;
        if (file.Resolve(root.Get("ParentTreeNextKey")) is { } current)
        {
            if (current is not double n || !file.IntegerValue(current) || n <= last)
                throw new InvalidDataException("Invalid ParentTreeNextKey.");
            next = (int)n;
        }

        CheckPriorAssignments(root,assignments,token);
        var keys = new HashSet<int>();
        int slots = 1_000_000;
        bool allocated = false;
        foreach (var (number,additions) in assignments)
        {
            token.ThrowIfCancellationRequested();
            var page = pages[number-1].Page;
            if (file.Resolve(page.Get("StructParent")) != null)
                throw new InvalidDataException("A whole-object binding cannot contain structural sequences.");
            int key;
            object?[] prior = [];
            if (file.Resolve(page.Get("StructParents")) is { } raw)
            {
                if (raw is not double p || !file.IntegerValue(raw) || !entries.TryGetValue((int)p,out var owner) ||
                    file.Resolve(owner) is not object?[] array)
                    throw new InvalidDataException("Missing page parent array.");
                key = (int)p;
                prior = array;
            }
            else
            {
                if (next >= int.MaxValue) throw new InvalidDataException("Structure parent index limit.");
                key = (int)next++;
                allocated = true;
                plan.Patch(page)["StructParents"] = key;
            }
            if (!keys.Add(key)) throw new InvalidDataException("Pages cannot share a structure parent index.");
            int highest = additions.Keys.Max();
            if (highest >= slots || prior.Length > slots) throw new InvalidDataException("Structure parent array limit.");
            var refs = new object?[Math.Max(prior.Length,highest+1)];
            slots -= refs.Length;
            prior.CopyTo(refs,0);
            foreach (var (id,binding) in additions)
            {
                if (binding.Prior is { } priorOwner)
                {
                    if (refs[id] is not Reference previous || previous!=priorOwner)
                        throw new InvalidDataException("A wrapped sequence must match its original ParentTree owner.");
                }
                else if (file.Resolve(refs[id]) != null)
                    throw new InvalidDataException("This MCID is already assigned.");
                refs[id] = binding.Parent;
            }
            CheckPageBindings(plan,number,refs,additions,utc,token);
            entries[key] = refs;
        }
        var tree = PdfFile.MakeNumberTree(plan,entries.Select(pair => (pair.Key,pair.Value)));
        if (old is Dict source)
            foreach (var (name,value) in source)
                if (name is not ("Limits" or "Nums" or "Kids")) tree[name] = value;
        var patch = plan.Patch(root);
        patch["ParentTree"] = plan.Add(tree);
        if (allocated) patch["ParentTreeNextKey"] = (int)next;
    }

    void CheckPageBindings(ObjectPlan plan,int page,object?[] refs,Dictionary<int,MarkAssignment> additions,
        DateTime utc,CancellationToken token)
    {
        var found = new HashSet<int>();
        var changes = new List<(PdfMarkedRange Range,PdfStructureArtifact Mark)>();
        int previousEnd = -1;
        foreach (var use in ReadProperties(page,token).Uses)
        {
            var range = use.Location.Range;
            var rawId = file.Resolve(use.Properties.Get("MCID"));
            if (range.Program.Kind != "Page" || range.End == null || rawId is not double id ||
                id < 0 || id >= refs.Length || !additions.ContainsKey((int)id) && file.Resolve(refs[(int)id]) == null) continue;
            if (!file.IntegerValue(rawId) || !found.Add((int)id) || range.Operator.OperatorIndex < previousEnd)
                throw new InvalidDataException("Nested, repeated or invalid structural page sequence.");
            if (additions.TryGetValue((int)id,out var assignment) && assignment.Artifact is { } mark)
            {
                if (use.Location is not { Tag:"NonStruct",Name:null,PropertyObject:null } ||
                    range.Depth!=0 || range.MarkedContentIds.Count!=1 || use.Properties.Count!=1 ||
                    use.Properties.Get("MCID") is not double)
                    throw new InvalidDataException("Expected a top-level NonStruct sequence with only an inline MCID.");
                changes.Add((range,mark));
            }
            previousEnd = range.End.OperatorIndex;
        }
        if (additions.Keys.Any(id => !found.Contains(id)))
            throw new InvalidDataException("Expected a complete marked-content sequence with this MCID on the selected page.");
        if (changes.Count>0) RewriteArtifacts(plan,page,changes,utc,token);
    }
}
