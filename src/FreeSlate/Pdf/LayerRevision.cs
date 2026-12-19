using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // Save only the explicit switches of the current configuration. Usage
    // applications, zoom, language and Print or Export events stay dynamic.
    void BuildLayerChanges(ObjectPlan plan,CancellationToken token)
    {
        RequireDocumentChange();
        if (string.CompareOrdinal(Version,"1.5") < 0 ||
            file.Dictionary(file.Catalog.Get("OCProperties")) is not { Stream:null } properties ||
            currentConfig < 0 || currentConfig >= layerConfigs.Count)
            throw new InvalidDataException("No writable optional content configuration.");
        var selected = layerConfigs[currentConfig];
        if (selected.Stream != null ||
            file.Resolve(selected.Get("BaseState")) is not (null or "ON" or "OFF" or "Unchanged") ||
            currentConfig == 0 && file.Name(selected.Get("BaseState"),"ON") != "ON")
            throw new InvalidDataException("Invalid layer configuration.");
        var off = new HashSet<Dict>();
        var on = new HashSet<Dict>();
        var all = new HashSet<Dict>();
        void Read(string key, HashSet<Dict> groups, Dict owner)
        {
            if (file.Resolve(owner.Get(key)) is not { } raw) return;
            if (raw is not object?[] items || items.Length > 250000)
                throw new InvalidDataException("Invalid layer array.");
            foreach (var item in items)
            {
                token.ThrowIfCancellationRequested();
                if (item is not Reference || file.Dictionary(item) is not { Stream:null } group ||
                    file.Name(group.Get("Type")) != "OCG" || !layerIndices.ContainsKey(group) ||
                    key != "OCGs" && !all.Contains(group) || !groups.Add(group))
                    throw new InvalidDataException("Invalid or repeated layer reference.");
            }
        }
        Read("OCGs",all,properties);
        Read("ON",on,selected);
        Read("OFF",off,selected);
        if (on.Overlaps(off) || all.Count != layerObjects.Count)
            throw new InvalidDataException("Inconsistent layer state arrays.");
        var basis = file.Name(selected.Get("BaseState"),"ON");
        bool changed = false;
        foreach (var (group,visible) in manualLayers)
        {
            if (!all.Contains(group) || lockedLayers.Contains(group))
                throw new InvalidOperationException("Cannot persist an unknown or locked layer.");
            bool? initial = on.Contains(group) ? true : off.Contains(group) ? false :
                basis == "Unchanged" ? null : basis == "ON";
            if (initial == visible) continue;
            on.Remove(group);
            off.Remove(group);
            if (visible && basis != "ON") on.Add(group);
            if (!visible && basis != "OFF") off.Add(group);
            changed = true;
        }
        if (!changed) return;
        // A configuration can be referenced by more than one slot. Replace
        // just the selected slot with a private copy and never mutate OCGs.
        var next = ObjectPlan.Copy(selected,"ON","OFF");
        object[] Members(HashSet<Dict> set) => layerObjects.Where(set.Contains)
            .Select(g => (object)file.ReferenceTo(g)).ToArray();
        if (on.Count != 0) next["ON"] = Members(on);
        if (off.Count != 0) next["OFF"] = Members(off);
        var config = plan.Add(next);
        var patch = properties.Number != null ? plan.Patch(properties) : ObjectPlan.Copy(properties);
        if (currentConfig == 0)
        {
            if (file.Dictionary(properties.Get("D")) != selected)
                throw new InvalidDataException("Missing default configuration.");
            patch["D"] = config;
        }
        else
        {
            var slots = file.Array(properties.Get("Configs")).ToArray();
            if (slots.Length != layerConfigs.Count-1 || file.Dictionary(slots[currentConfig-1]) != selected)
                throw new InvalidDataException("Inconsistent layer configuration list.");
            slots[currentConfig-1] = config;
            patch["Configs"] = slots;
        }
        if (properties.Number == null) plan.Patch(file.Catalog)["OCProperties"] = patch;
    }
}
