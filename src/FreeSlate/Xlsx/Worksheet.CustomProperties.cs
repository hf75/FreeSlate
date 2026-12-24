using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

// What programs keep with a sheet that nobody sees: names with texts, each in a part of its own.
public sealed partial class Worksheet
{
    const string PropertyType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customProperty", PropertyContent = "application/vnd.openxmlformats-officedocument.spreadsheetml.customProperty";

    static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>What programs keep with the sheet: names and texts in their order. The user does not see them.</summary>
    public IReadOnlyList<KeyValuePair<string, string>> CustomProperties
    {
        get
        {
            Load();
            var found = new List<KeyValuePair<string, string>>();
            if (Part == null || Sections.Find(s => s.Name == "customProperties")?.Markup is not { } markup)
                return found;
            foreach (var one in SheetMarkup.Parse(markup)?.Elements().Where(e => e.Name.LocalName == "customPr") ?? [])
            {
                var id = one.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value;
                var target = id == null ? null : Workbook.Package.Relationship(Part, id)?.Target;
                found.Add(new((string?)one.Attribute("name") ?? "", target != null && Workbook.Package.Exists(target) ? Encoding.Unicode.GetString(Workbook.Package.ReadBytes(target)) : ""));
            }
            return found;
        }
    }

    /// <summary>Puts other names and texts in the place of those a program kept with the sheet.</summary>
    public void SetCustomProperties(IReadOnlyList<KeyValuePair<string, string>> properties)
    {
        ArgumentNullException.ThrowIfNull(properties);
        Load();
        if (Part == null)
            throw new InvalidOperationException("The sheet has no part that could keep them.");
        var made = new List<(string Name, string Id)>();
        foreach (var (name, value) in properties)
        {
            var part = SheetParts.Free(Workbook.Package, "/xl/customProperty", ".bin");
            made.Add((name, SheetParts.Add(Workbook.Package, Part, part, Encoding.Unicode.GetBytes(value), PropertyType, PropertyContent)));
        }
        SheetSections.Change(this, "customProperties", list =>
        {
            list.RemoveAll();
            foreach (var (name, id) in made)
                list.Add(new XElement(list.Name.Namespace + "customPr", new XAttribute("name", name), new XAttribute(Relationships + "id", id)));
        });
        Touch();
    }
}
