using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

// The changes a spreadsheet keeps (table:tracked-changes): those the file has stay as they are, but for where their cells are now; new ones come behind them.
sealed partial class OdfMerge
{
    /// <summary>What a change holds, in its order.</summary>
    static readonly XName[] Changed = [Table("cell-address"), Table("source-range-address"), Table("target-range-address"), Office("change-info"), Table("dependencies"), Table("deletions"), Table("cut-offs"), Table("previous"), Docx.Wml.Own + "undo"];

    /// <summary>Whether the file has no settings and what it is to say now asks for some.</summary>
    bool asksSettings;

    /// <summary>What the settings say of the workbook itself, each with the word for what is usual, where nothing is said.</summary>
    static readonly (string Name, string Usual)[] OfBook = [("TrackedChangesProtectionKey", ""), ("AutoCalculate", "true"), ("LoadReadonly", "false")];

    /// <summary>Carries over what was changed in these settings: the key that protects the keeping of changes, whether formulas are worked out by themselves, whether the file is to be opened for reading.</summary>
    void Settled()
    {
        const string Holder = "ooo:configuration-settings";
        static XElement? Named(XElement? holder, string kind, string name) => holder?.Descendants(Config(kind)).FirstOrDefault(i => (string?)i.Attribute(Config("name")) == name);
        foreach (var (name, usual) in OfBook)
        {
            var (was, said) = (Named(before.Settings, "config-item", name), Named(after.Settings, "config-item", name));
            if ((was?.Value ?? usual) == (said?.Value ?? usual))
                continue;
            if (Named(original.Settings, "config-item", name) is { } own)
                own.Value = said?.Value ?? usual;
            else if (said == null)
                continue;
            else if (original.Settings?.Element(Office("settings")) is { } settings)
            {
                var set = Named(settings, "config-item-set", Holder);
                if (set == null)
                    settings.Add(set = new XElement(Config("config-item-set"), new XAttribute(Config("name"), Holder)));
                set.Add(new XElement(said));
            }
            else
            {
                asksSettings = true;
                continue;
            }
            settingsChanged = true;
        }
    }

    void Changes(XElement own, XElement was, XElement now, List<Leaf> leaves)
    {
        var name = Table("tracked-changes");
        var (first, second, there) = (was.Element(name), now.Element(name), own.Element(name));
        if (first == null && second == null || first != null && second != null && Canon(first, before, master: false) == Canon(second, after, master: false))
            return;
        if (second == null)
        {
            there?.Remove();
            return;
        }
        if (there == null)
            Enter(own, there = new XElement(name), Book);
        if ((string?)there.Attribute(Table("track-changes")) == "false")
            there.SetAttributeValue(Table("track-changes"), "true");

        // The changes are numbered by their places in the file; a new one gets a number no other has.
        var id = Table("id");
        string? Id(XElement e) => (string?)e.Attribute(id);
        var mine = there.Elements().ToList();
        XElement? Mine(string said) => first != null && int.TryParse(said.AsSpan(2), NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number >= 1 && number <= mine.Count ? mine[number - 1] : null;
        var olds = (first?.Elements() ?? []).Where(e => Id(e) is { } said && Mine(said) != null).ToDictionary(e => Id(e)!, StringComparer.Ordinal);
        var known = mine.Select(Id).OfType<string>().ToHashSet(StringComparer.Ordinal);
        var ids = new Dictionary<string, string>(StringComparer.Ordinal);
        var free = 0;
        string Free()
        {
            string made;
            do
                made = "ct" + Say(++free);
            while (!known.Add(made));
            return made;
        }
        foreach (var said in olds.Keys)
        {
            var element = Mine(said)!;
            if (Id(element) == null)
                element.SetAttributeValue(id, Free());
            ids[said] = Id(element)!;
        }
        var news = second.Elements().Where(e => Id(e) != null).ToList();
        foreach (var fresh in news)
        {
            if (!ids.ContainsKey(Id(fresh)!))
                ids[Id(fresh)!] = Free();
        }

        // The tables are counted with those the workbook has no sheets for.
        var places = own.Elements(Table("table")).Select((e, i) => (Table: e, Place: i)).ToDictionary(p => p.Table, p => p.Place);
        string Told(XElement holder, XAttribute attribute)
        {
            if (attribute.Name == id || attribute.Name == Table("rejecting-change-id"))
                return ids.GetValueOrDefault(attribute.Value, attribute.Value);
            var counts = attribute.Name == Table("table") || attribute.Name == "table" && holder.Name == Docx.Wml.Own + "undo" || attribute.Name == Table("start-table") || attribute.Name == Table("end-table") || attribute.Name == Table("position") && (string?)holder.Attribute(Table("type")) == "table";
            return counts && int.TryParse(attribute.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var sheet) && sheet < leaves.Count && places.TryGetValue(leaves[sheet].Own, out var place) ? Say(place) : attribute.Value;
        }
        XElement Made(XElement e) => new(e.Name, e.Attributes().Where(a => !a.IsNamespaceDeclaration && !Passed(e, a.Name)).Select(a => new XAttribute(a.Name, Told(e, a))),
            e.Nodes().Select(n => n is XElement inner ? (XNode)Made(inner) : new XText((n as XText)?.Value ?? "")));
        void Carried(XElement to, XElement old, XElement fresh)
        {
            // An address says a cell or an area: never some of both.
            if (fresh.Name.LocalName.EndsWith("-address", StringComparison.Ordinal))
            {
                to.Attributes().Where(a => a.Name.Namespace == OdfNs.Table).Remove();
                foreach (var attribute in fresh.Attributes().Where(a => a.Name.Namespace == OdfNs.Table))
                    to.SetAttributeValue(attribute.Name, Told(fresh, attribute));
                return;
            }
            foreach (var attribute in old.Attributes().Concat(fresh.Attributes()).Select(a => a.Name).Distinct().ToList())
            {
                if ((string?)old.Attribute(attribute) != (string?)fresh.Attribute(attribute) && !Passed(fresh, attribute))
                    to.SetAttributeValue(attribute, fresh.Attribute(attribute) is { } value ? Told(fresh, value) : null);
            }
            foreach (var kind in old.Elements().Concat(fresh.Elements()).Select(e => e.Name).Distinct().ToList())
            {
                var (one, other, kept) = (old.Elements(kind).ToList(), fresh.Elements(kind).ToList(), to.Elements(kind).ToList());
                if (one.Count == other.Count && one.Zip(other).All(p => Canon(p.First, before, master: false) == Canon(p.Second, after, master: false)))
                    continue;
                if (one.Count == 1 && other.Count == 1 && kept.Count == 1)
                {
                    Carried(kept[0], one[0], other[0]);
                    continue;
                }
                var made = other.Select(Made).ToList();
                if (kept.Count > 0)
                    kept[0].AddBeforeSelf(made);
                else
                    made.ForEach(m => Enter(to, m, Changed));
                kept.Remove();
            }
            if (!old.HasElements && !fresh.HasElements && old.Value != fresh.Value)
                to.Value = fresh.Value;
        }
        foreach (var fresh in news)
        {
            if (!olds.Remove(Id(fresh)!, out var old))
                there.Add(Made(fresh));
            else if (Canon(old, before, master: false) != Canon(fresh, after, master: false))
                Carried(Mine(Id(fresh)!)!, old, fresh);
        }
        // Those that are forgotten.
        foreach (var said in olds.Keys)
            Mine(said)!.Remove();
    }
}
