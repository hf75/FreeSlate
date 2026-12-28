using System.Numerics;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // Pages can only be changed in a document that is not signed.
    void RequireAssembly()
    {
        if (!AccessRights.CanAssemble) throw new UnauthorizedAccessException("PDF permissions prohibit page assembly.");
        if (HasXfa) throw new NotSupportedException("The pages of an XFA form come from its template and cannot be changed.");
        _ = DisplayFields;
        if (ProtectedHistory) throw new UnauthorizedAccessException("The signatures of the document prohibit changing its pages.");
    }

    Reference[] PageOrder => pages.Select(p => file.ReferenceTo(p.Page)).ToArray();

    internal void BuildPageDeletion(ObjectPlan plan,IReadOnlyCollection<int> numbers,CancellationToken token)
    {
        RequireAssembly();
        var gone = numbers.ToHashSet();
        if (gone.Any(n => n < 1 || n > PageCount)) throw new ArgumentOutOfRangeException(nameof(numbers));
        if (gone.Count == 0) return;
        if (gone.Count == PageCount) throw new InvalidOperationException("A PDF document needs a page.");
        var objects = new PdfFile.PlannedObjects(file,plan);
        var order = PageOrder;
        var labels = PageLabelValues()?.Where((_,i) => !gone.Contains(i+1)).ToArray();
        // The tree first: the pages that go still have to say what they had from it.
        Rearrange(objects,order.Where((_,i) => !gone.Contains(i+1)).ToArray(),labels);
        new PageRemoval(this,objects,gone,token).Run();
        DropEmptyTree(objects,file.ReferenceTo(file.Catalog));
    }

    // The new order of the pages, by their numbers so far.
    internal void BuildPageOrder(ObjectPlan plan,IReadOnlyList<int> order,CancellationToken token)
    {
        RequireAssembly();
        token.ThrowIfCancellationRequested();
        if (order.Count != PageCount || order.Any(n => n < 1 || n > PageCount) || order.Distinct().Count() != order.Count)
            throw new ArgumentException("Expected every page of the document once.",nameof(order));
        if (order.Select((n,i) => n == i+1).All(same => same)) return;
        var before = PageOrder;
        var labels = PageLabelValues() is { } old ? order.Select(n => old[n-1]).ToArray() : null;
        Rearrange(new(file,plan),order.Select(n => before[n-1]).ToArray(),labels);
    }

    internal void BuildPages(ObjectPlan plan,IReadOnlyList<PdfPageEdit> edits,CancellationToken token)
    {
        if (edits.Count == 0) return;
        var utc = DateTime.UtcNow;
        BuildPageChanges(plan,edits,utc,token,Version);
        BuildPrinterMarks(plan,edits,Version,utc,token);
    }

    // A page without content, whose first number is the given one.
    internal void BuildBlankPage(ObjectPlan plan,int at,double width,double height,CancellationToken token)
    {
        RequireAssembly();
        token.ThrowIfCancellationRequested();
        var page = plan.Add(new Dict
        {
            ["Type"] = "Page", ["MediaBox"] = new object[] { 0,0,width,height }, ["Resources"] = new Dict()
        });
        var order = PageOrder.ToList();
        order.Insert(at-1,page);
        var labels = PageLabelValues()?.ToList();
        labels?.Insert(at-1,new("","",1));
        Rearrange(new(file,plan),order,labels);
    }

    /// <summary>Put pages of a document before the given one of this document. They can be pages of this one.</summary>
    internal void BuildPageInsertion(ObjectPlan plan,int at,PdfDocument source,IReadOnlyList<int> numbers,PdfImportOptions options,CancellationToken token)
    {
        RequireAssembly();
        if (numbers.Count == 0) return;
        source = source.Ordered(this,token,out var temporary);
        using (temporary)
        {
            var objects = new PdfFile.PlannedObjects(file,plan);
            var order = PageOrder.ToList();
            var added = new PageImport(this,source,objects,numbers,options,token).Run(order,at-1);
            order.InsertRange(at-1,added);
            var labels = PageLabelValues()?.ToList();
            labels?.InsertRange(at-1,source.LabelsOf(numbers));
            Rearrange(objects,order,labels);
        }
    }

    /// <summary>Let pages, beginning with the given one, show what pages of a document show.</summary>
    internal void BuildPageReplacement(ObjectPlan plan,int first,PdfDocument source,IReadOnlyList<int> numbers,PdfImportOptions options,CancellationToken token)
    {
        RequireAssembly();
        if (!AccessRights.CanModify) throw new UnauthorizedAccessException("PDF permissions prohibit document changes.");
        if (numbers.Count == 0) return;
        source = source.Ordered(this,token,out var temporary);
        using (temporary)
        {
            var objects = new PdfFile.PlannedObjects(file,plan);
            var catalog = file.ReferenceTo(file.Catalog);
            var order = PageOrder;
            var covered = order[(first-1)..(first-1+numbers.Count)];
            if (PdfFile.StructureEditor.Open(objects,catalog) is { } tags)
            {
                tags.RemovePages(covered.Select((r,i) => (r,pages[first-1+i].Resources)).ToDictionary(p => p.r,p => p.Resources),null);
                tags.Write();
            }
            new PageImport(this,source,objects,numbers,options,token) { Onto = covered }.Run(order,first-1);
            DropEmptyTree(objects,catalog);
        }
    }

    // A document in which nothing is tagged any more is not a tagged one.
    void DropEmptyTree(PdfFile.PlannedObjects objects,Reference catalog)
    {
        if (PdfFile.StructureEditor.Open(objects,catalog) is not { Empty:true }) return;
        objects.Set(catalog,"StructTreeRoot",null);
        objects.Set(catalog,"MarkInfo",null);
        foreach (var page in PageOrder)
        {
            if (objects.Dictionary(page) is not { } d) continue;
            if (d.Get("StructParents") != null) objects.Set(page,"StructParents",null);
            foreach (var raw in objects.Array(d.Get("Annots")))
                if (raw is Reference r && objects.Dictionary(r)?.Get("StructParent") != null) objects.Set(r,"StructParent",null);
        }
    }

    IEnumerable<PageLabelValue> LabelsOf(IReadOnlyList<int> numbers)
    {
        var labels = PageLabelValues();
        return numbers.Select(n => labels?[n-1] ?? new("","D",n));
    }

    // A document whose objects can be addressed one by one. One that is damaged is put in order for it.
    PdfDocument Ordered(PdfDocument target,CancellationToken token,out PdfDocument? temporary)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        CheckExtraction();
        temporary = this == target || CanContinue ? null : Next(Consolidated(null,token));
        return temporary ?? this;
    }

    /// <summary>A new document with the pages of others, one after the other.</summary>
    internal static byte[] Joined(IReadOnlyList<(PdfDocument Source,IReadOnlyList<int> Pages,PdfImportOptions Options)> parts,CancellationToken token)
    {
        using var blank = Blank(1,1);
        var plan = blank.file.CreateWholePlan();
        var objects = new PdfFile.PlannedObjects(blank.file,plan);
        var catalog = blank.file.ReferenceTo(blank.file.Catalog);
        var order = new List<Reference>();
        var labels = new List<PageLabelValue>();
        bool labelled = false, marked = true, tagged = false;
        var first = parts.Count == 0 ? null : new PdfFile.PlannedObjects(parts[0].Source.file,null);
        bool intended = parts.Count > 1 && parts.Skip(1).All(p => first!.Alike(first.File.Catalog.Get("OutputIntents"),new(p.Source.file,null),p.Source.file.Catalog.Get("OutputIntents")));
        foreach (var (document,pages,options) in parts)
        {
            var source = document.Ordered(blank,token,out var temporary);
            using (temporary)
            {
                order.AddRange(new PageImport(blank,source,objects,pages,options,token) { Alone = parts.Count == 1, SameIntents = intended }.Run(order,order.Count));
                labelled |= source.PageLabelValues() != null;
                labels.AddRange(source.LabelsOf(pages));
                marked &= source.file.Resolve(source.file.Dictionary(source.file.Catalog.Get("MarkInfo"))?.Get("Marked")) is true;
                tagged |= objects.Dictionary(catalog)!.Get("StructTreeRoot") != null;
            }
        }
        if (order.Count == 0) throw new InvalidOperationException("A PDF document needs a page.");
        // A document is a tagged one only if all of it is.
        if (parts.Count > 1 && tagged && marked) objects.Set(catalog,"MarkInfo",new Dict { ["Marked"] = true });
        if (parts.Count > 1 && Common(parts.Select(p => p.Source.file.Text(p.Source.file.Catalog.Get("Lang")))) is { Length:>0 } language)
            objects.Set(catalog,"Lang",PdfFile.TextBytes(language));
        var placeholder = blank.file.ReferenceTo(blank.pages[0].Page);
        blank.Rearrange(objects,order,labelled ? labels : null);
        objects.Erase(placeholder);
        return blank.Consolidated(plan,token);

        static string? Common(IEnumerable<string> values)
        {
            var all = values.Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            return all.Length == 1 ? all[0] : null;
        }
    }

    /// <summary>A document with one empty page.</summary>
    internal static PdfDocument Blank(double width,double height)
    {
        string id = Convert.ToHexString(System.Security.Cryptography.RandomNumberGenerator.GetBytes(16));
        var text = new System.Text.StringBuilder("%PDF-1.7\n%\u00e2\u00e3\u00cf\u00d3\n");
        var starts = new List<int>();
        foreach (string body in new[]
        {
            "<</Type/Catalog/Pages 2 0 R>>", "<</Type/Pages/Kids[3 0 R]/Count 1>>",
            $"<</Type/Page/Parent 2 0 R/MediaBox[0 0 {PageOverlay.Numbers(width,height)}]/Resources<<>>>>"
        })
        {
            starts.Add(text.Length);
            text.Append(starts.Count).Append(" 0 obj\n").Append(body).Append("\nendobj\n");
        }
        int directory = text.Length;
        text.Append("xref\n0 4\n0000000000 65535 f\r\n");
        foreach (int start in starts) text.Append(start.ToString("D10",System.Globalization.CultureInfo.InvariantCulture)).Append(" 00000 n\r\n");
        text.Append($"trailer\n<</Size 4/Root 1 0 R/ID[<{id}><{id}>]>>\nstartxref\n{directory}\n%%EOF\n");
        return new(new PdfFile(System.Text.Encoding.Latin1.GetBytes(text.ToString()),null,null));
    }

    // The labels of all pages go if the first number is zero.
    internal void BuildPageLabels(ObjectPlan plan,int first,int last,string style,string prefix,int start,CancellationToken token)
    {
        RequireDocumentChange();
        token.ThrowIfCancellationRequested();
        var objects = new PdfFile.PlannedObjects(file,plan);
        var catalog = file.ReferenceTo(file.Catalog);
        if (first == 0)
        {
            if (file.Catalog.Get("PageLabels") != null) objects.Set(catalog,"PageLabels",null);
            return;
        }
        var labels = PageLabelValues() ?? Enumerable.Range(1,PageCount).Select(n => new PageLabelValue("","D",n)).ToArray();
        for (int n = first; n <= last; n++) labels[n-1] = new(prefix,style,start+(BigInteger)(n-first));
        SavePageLabels(objects,catalog,labels);
    }

    void Rearrange(PdfFile.PlannedObjects objects,IReadOnlyList<Reference> order,IReadOnlyList<PageLabelValue>? labels)
    {
        var catalog = file.ReferenceTo(file.Catalog);
        var tree = new PdfFile.PageArrangement(objects,catalog);
        var unmoved = tree.Arrange(order);
        SettleParts(objects,catalog,order,unmoved);
        SettlePrintRange(objects,catalog,order);
        if (labels != null) SavePageLabels(objects,catalog,labels);
    }

    // Table 147. The pages that a print dialog offers first are given by their numbers.
    void SettlePrintRange(PdfFile.PlannedObjects objects,Reference catalog,IReadOnlyList<Reference> order)
    {
        if (file.Dictionary(file.Catalog.Get("ViewerPreferences")) is not { Stream:null } preferences ||
            file.Array(preferences.Get("PrintPageRange")) is not { Length:>0 } limits) return;
        var chosen = new HashSet<Reference>();
        for (int i = 0; i+1 < limits.Length; i += 2)
            if (file.Resolve(limits[i]) is double first && file.Resolve(limits[i+1]) is double last)
                for (int n = (int)Math.Clamp(first,1,PageCount+1.0); n <= last && n <= PageCount; n++) chosen.Add(file.ReferenceTo(pages[n-1].Page));
        var known = pages.Select(p => file.ReferenceTo(p.Page)).ToHashSet();
        var ranges = new List<object?>();
        bool open = false;
        for (int i = 0; i < order.Count; i++)
        {
            // A new page belongs to the ones around it.
            bool wanted = chosen.Contains(order[i]) || !known.Contains(order[i]) && open &&
                order.Skip(i+1).FirstOrDefault(known.Contains) is var next && chosen.Contains(next);
            if (wanted && !open) ranges.AddRange([i+1,i+1]);
            else if (wanted) ranges[^1] = i+1;
            open = wanted;
        }
        if (ranges.Count == limits.Length && ranges.Select((n,i) => file.Resolve(limits[i]) is double old && old == (int)n!).All(same => same)) return;
        objects.Set(objects.Own(catalog,"ViewerPreferences")!.Value,"PrintPageRange",ranges.Count == 0 ? null : ranges.ToArray());
    }

    // 14.12.3. The parts of a document cover its pages one after the other. A page that comes to another place
    // belongs to the part of the page before it there, and a part without pages goes.
    static void SettleParts(PdfFile.PlannedObjects objects,Reference catalog,IReadOnlyList<Reference> order,IReadOnlySet<Reference> unmoved)
    {
        if (objects.Dictionary(catalog)!.Get("DPartRoot") == null) return;
        var part = new Reference?[order.Count];
        for (int i = 0; i < order.Count; i++)
            if (unmoved.Contains(order[i]) && objects.Dictionary(order[i])!.Get("DPart") is Reference own && objects.Dictionary(own) is { Stream:null })
                part[i] = objects.Final(own);
        for (int i = 1; i < order.Count; i++) part[i] ??= part[i-1];
        for (int i = order.Count-2; i >= 0; i--) part[i] ??= part[i+1];
        var ranges = new Dictionary<Reference,(int First,int Last)>();
        bool valid = objects.Dictionary(catalog)!.Get("DPartRoot") is Reference && part[0] != null;
        for (int i = 0; valid && i < order.Count; i++)
            if (i > 0 && part[i] == part[i-1]) ranges[part[i]!.Value] = (ranges[part[i]!.Value].First,i);
            else valid = ranges.TryAdd(part[i]!.Value,(i,i));
        if (!valid)
        {
            // Parts that did not fit the pages before cannot fit them now.
            objects.Set(catalog,"DPartRoot",null);
            foreach (var page in order)
                if (objects.Dictionary(page)!.Get("DPart") != null) objects.Set(page,"DPart",null);
            return;
        }
        for (int i = 0; i < order.Count; i++)
            if (objects.Dictionary(order[i])!.Get("DPart") is not Reference own || objects.Final(own) != part[i]) objects.Set(order[i],"DPart",part[i]);
        foreach (var (leaf,(first,last)) in ranges)
        {
            objects.Set(leaf,"Start",order[first]);
            objects.Set(leaf,"End",first == last ? null : order[last]);
        }

        var root = (Reference)objects.Dictionary(catalog)!.Get("DPartRoot")!;
        var nodes = new List<Reference>();
        var pending = new Stack<object?>([objects.Dictionary(root)?.Get("DPartRootNode")]);
        var seen = new HashSet<Reference>();
        while (pending.TryPop(out var raw))
        {
            if (raw is not Reference r || objects.Dictionary(r) is not { Stream:null } node || !seen.Add(objects.Final(r))) continue;
            if (seen.Count > 1_000_000) throw new InvalidDataException("PDF document part limit.");
            nodes.Add(objects.Final(r));
            foreach (var group in objects.Array(node.Get("DParts")))
                foreach (var kid in objects.Array(group)) pending.Push(kid);
        }
        var gone = new HashSet<Reference>();
        // Every node stands before the ones below it.
        for (int i = nodes.Count-1; i > 0; i--)
        {
            var groups = objects.Array(objects.Dictionary(nodes[i])!.Get("DParts"));
            if (groups.Length == 0 ? !ranges.ContainsKey(nodes[i]) : !Filter(nodes[i],groups)) gone.Add(nodes[i]);
        }
        if (nodes.Count != 0) Filter(nodes[0],objects.Array(objects.Dictionary(nodes[0])!.Get("DParts")));
        foreach (var node in gone) objects.Erase(node);

        bool Filter(Reference node,object?[] groups)
        {
            var rest = groups.Select(g => objects.Array(g).Where(k => k is Reference r && !gone.Contains(objects.Final(r))).ToArray()).Where(g => g.Length != 0).ToArray();
            if (rest.Sum(g => g.Length) != groups.Sum(g => objects.Array(g).Length)) objects.Set(node,"DParts",rest.Cast<object?>().ToArray());
            return rest.Length != 0;
        }
    }

    /// <summary>12.4.2. What a page shows as its number: a prefix and a number in one of the styles D, R, r, A
    /// and a. Without a style it is the prefix alone.</summary>
    internal readonly record struct PageLabelValue(string Prefix,string Style,BigInteger Number)
    {
        internal bool Follows(PageLabelValue other) =>
            Prefix == other.Prefix && Style == other.Style && (Style.Length == 0 || Number == other.Number+1);
    }

    // Null in a document that only counts its pages.
    internal PageLabelValue[]? PageLabelValues()
    {
        if (LabelIndex(PageCount) < 0) return null;
        return Enumerable.Range(1,PageCount).Select(n => ReadPageLabel(n) is var label ? new PageLabelValue(label.Prefix,label.Style,label.Number) : default).ToArray();
    }

    static void SavePageLabels(PdfFile.PlannedObjects objects,Reference catalog,IReadOnlyList<PageLabelValue> labels)
    {
        var ranges = new List<(int,object)>();
        for (int i = 0; i < labels.Count; i++)
        {
            var label = labels[i];
            if (i > 0 && label.Follows(labels[i-1])) continue;
            var range = new Dict();
            if (label.Style.Length != 0) range["S"] = label.Style;
            if (label.Prefix.Length != 0) range["P"] = PdfFile.TextBytes(label.Prefix);
            if (label.Style.Length != 0 && !label.Number.IsOne) range["St"] = label.Number <= int.MaxValue ? (int)label.Number : (double)label.Number;
            ranges.Add((i,range));
        }
        // Pages that are only counted need no labels.
        bool plain = ranges.Count == 1 && labels[0] == new PageLabelValue("","D",1);
        objects.Set(catalog,"PageLabels",plain ? null : objects.Add(PdfFile.MakeNumberTree(objects.Plan,ranges)));
    }
}
