namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // ISO 32000-1, 7.5.8.4. Keep a second view only for the current
    // hybrid save. The normal index continues to give priority to its
    // supplemental stream. Historical saves build their own views.
    Dictionary<int,Address>? classicRows;

    sealed partial class EditionChecks
    {
        HashSet<object>? classicObjects;

        void PrepareClassicView()
        {
            if (file.Version=="2.0" || file.classicRows is not { } rows) return;
            if (file.Revisions.Count==1 && file.Revisions[0].CrossReferenceKind=="Hybrid")
                file.Violation("7.5.8.4","HybridInitialSection","The initial classic table cannot contain XRefStm in PDF 1.7.");

            // Check the retired fallback independently of reachability.
            // An unreferenced member can also be reused by an older editor
            // if it was accidentally placed on the classic free list.
            foreach (int id in file.supplementalIds)
            {
                Charge();
                if (id==0 || !file.index.TryGetValue(id,out var live) || live.Offset<0) continue;
                if (live.Container==0 && file.Revisions.Count>0 && live.Offset==file.Revisions[^1].SupplementalOffset)
                    continue;
                if (rows.TryGetValue(id,out var other) &&
                    (other is { Offset:<0,Generation:65535 } || other.Offset>=0 && other.Generation==live.Generation))
                    continue;
                report.Add("7.5.8.4","HybridPlaceholder",
                    $"Object {id} needs a retired generation-65535 entry in the classic fallback.");
            }
            classicObjects=new(ReferenceEqualityComparer.Instance);
            var work=new Queue<(object Item,int? Owner)>();
            void Reach(object? value,bool required,int? owner)
            {
                Charge();
                if (value is Reference reference)
                {
                    if (Hidden(reference,required,owner)) return;
                    // A distinct, live fallback definition is examined with
                    // its own earlier index, rather than the replacement body.
                    if (!rows.TryGetValue(reference.Id,out var fallback) ||
                        file.index.GetValueOrDefault(reference.Id)!=fallback) return;
                    value=file.Resolve(reference);
                }
                if (value is not (Dict or object?[]) || !classicObjects.Add(value)) return;
                if (classicObjects.Count>1_000_000) throw new InvalidDataException("Hybrid visibility graph limit.");
                work.Enqueue((value,(value as Dict)?.Number ?? owner));
            }

            Reach(file.trailer.Get("Root"),true,null);
            while (work.TryDequeue(out var node))
            {
                if (node.Item is object?[] array)
                {
                    foreach (var item in array) Reach(item,true,node.Owner);
                }
                else if (node.Item is Dict map)
                {
                    foreach (var pair in map)
                    {
                        // Explicit resources on a visible content stream
                        // are needed even where a schema marks them optional.
                        Reach(pair.Value,map.Stream!=null && pair.Key=="Resources",node.Owner);
                    }
                }
            }
        }

        bool Hidden(Reference reference,bool required,int? owner)
        {
            while (file.index.TryGetValue(reference.Id,out var current) && current.Offset>=0 &&
                current.Generation==reference.Generation)
            {
                Charge();
                if (!file.classicRows!.TryGetValue(reference.Id,out var fallback) ||
                    fallback.Offset<0 || fallback.Generation!=reference.Generation)
                {
                    if (required)
                    {
                        int? saved=report.ObjectNumber;
                        report.ObjectNumber=owner;
                        report.Add("7.5.8.4","HybridHiddenRequired",
                            "An object needed by the classic reader is visible only in the supplemental stream.");
                        report.ObjectNumber=saved;
                    }
                    return true;
                }
                if (fallback!=current || !file.aliases.TryGetValue(reference.Id,out reference)) break;
            }
            return false;
        }

        void CheckClassicEntry(string name,EditionModel.Rule rule,Dict owner,Reference reference)
        {
            if (classicObjects?.Contains(owner)!=true) return;
            bool mandatory=rule.Mandatory ||
                name is "Resource" or "FontMap" or "ColorSpaceMap" or "GraphicsStateParameterMap" or
                    "CharProcMap" or "PatternMap" or "ShadingMap" or "XObjectMap" ||
                name=="PageObject" && rule.Key=="Parent" ||
                name.StartsWith("Font",StringComparison.Ordinal) && rule.Key is "FontDescriptor" or "Widths" or "W" or "W2" ||
                name is "Outline" or "OutlineItem" && rule.Key is "First" or "Last" or "Next" or "Prev";
            if (mandatory) Hidden(reference,true,owner.Number ?? report.ObjectNumber);
        }
    }
}
