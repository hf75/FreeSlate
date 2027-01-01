using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Pptx;

/// <summary>
/// A workbook on whose sheet an object of a slide lies while it is changed, where what changes such objects on sheets does the same for it: its parts are put into the workbook's package under names of
/// their own, with all they name, and are taken back into the presentation when the change is made: those that are other than they were, those that are new, without those that went.
/// </summary>
abstract class SheetDesk(Workbook book)
{
    protected const string PackageType = SlideList.OfficeRelationships + "/package";
    const string Own = "/ppt/", Theirs = "/xl/";

    static readonly XNamespace Rel = SlideList.RelationshipsNs;

    protected Workbook Book => book;

    /// <summary>The names the parts have in the workbook, by those they have in the presentation.</summary>
    protected Dictionary<string, string> Names { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The name a part of the workbook has in the presentation; null for one that is new.</summary>
    protected string? Known(string mine) => Names.FirstOrDefault(n => n.Value.Equals(mine, StringComparison.OrdinalIgnoreCase)).Key;

    /// <summary>Puts a part of the presentation into the workbook's package, with all it names but workbooks; gives the name it has there.</summary>
    protected string Put(PresentationDocument.Edit edit, string part)
    {
        if (Names.TryGetValue(part, out var known))
            return known;
        var package = Book.Package;
        var name = part.StartsWith(Own, StringComparison.OrdinalIgnoreCase) ? Theirs + part[Own.Length..] : "/xl" + part;
        if (package.Exists(name))
            name = SheetParts.Free(package, Path.ChangeExtension(name, null).TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9'), Path.GetExtension(name));
        Names[part] = name;
        package.Replace(name, edit.Bytes(part));
        SheetParts.SetType(package, name, edit.ContentType(part));
        var links = edit.Relationships(part);
        if (links.Count > 0)
        {
            var root = new XElement(Rel + "Relationships");
            // The workbook, and what is missing, keep their numbers taken without leading anywhere.
            foreach (var link in links)
            {
                var held = !link.External && link.Type != PackageType && edit.Exists(link.Target);
                root.Add(Relationship(link.Id, link.Type, held ? SlideList.Relative(name, Put(edit, link.Target)) : link.Target, !held));
            }
            package.Replace(OpcPackage.RelationshipsPart(name), PackageParts.Bytes(new XDocument(root)));
        }
        return name;
    }

    /// <summary>Has a part of the workbook's package name something outside of the file; gives the relationship's id, the one there is where it does already.</summary>
    protected string Lead(string part, string type, string target)
    {
        var (package, name, had) = (Book.Package, OpcPackage.RelationshipsPart(part), Links(part));
        if (had.Find(h => h.External && h.Type == type && h.Target == target) is { } known)
            return known.Id;
        var id = Enumerable.Range(1, had.Count + 1).Select(n => "rId" + n.ToString(CultureInfo.InvariantCulture)).First(n => !had.Exists(h => h.Id == n));
        var root = package.Exists(name) ? package.ReadXml(name).Root! : new XElement(Rel + "Relationships");
        root.Add(Relationship(id, type, target, true));
        package.Replace(name, PackageParts.Bytes(new XDocument(root)));
        return id;
    }

    static XElement Relationship(string id, string type, string target, bool external) =>
        new(Rel + "Relationship", new XAttribute("Id", id), new XAttribute("Type", type), new XAttribute("Target", target), external ? new XAttribute("TargetMode", "External") : null);

    protected List<Relationship> Links(string part) => [.. Book.Package.Relationships(part)];

    /// <summary>Has a part in the presentation name what it names in the workbook's package: parts that came from there keep their place, others are added.</summary>
    protected void Relate(PresentationDocument.Edit edit, string part, IEnumerable<Relationship> links, Dictionary<string, string> given)
    {
        var wanted = links.ToList();
        var had = edit.Relationships(part);
        foreach (var link in had.Where(h => h.Type != PackageType && !wanted.Exists(w => w.Id == h.Id && Leads(w, h))).ToList())
            edit.Unrelate(part, link.Id);
        foreach (var link in wanted.Where(w => !had.Any(h => h.Id == w.Id && Leads(w, h))).ToList())
        {
            // What did not come along with the chart, because it was missing, stands outside here.
            if (link.External)
                edit.RelateAs(part, link.Id, link.Type, link.Target, true);
            else
                edit.RelateAs(part, link.Id, link.Type, Give(link.Target));
        }
        foreach (var link in wanted.Where(l => !l.External))
            Give(link.Target);

        bool Leads(Relationship now, Relationship then) => now.Type == then.Type && (now.External ? now.Target == then.Target : Names.TryGetValue(then.Target, out var name) && name.Equals(now.Target, StringComparison.OrdinalIgnoreCase));

        string Give(string mine)
        {
            if (given.TryGetValue(mine, out var there))
                return there;
            var (package, known) = (Book.Package, Known(mine));
            var bytes = package.ReadBytes(mine);
            if (known != null && edit.Exists(known))
            {
                given[mine] = known;
                if (!edit.Bytes(known).AsSpan().SequenceEqual(bytes))
                    edit.Replace(known, bytes);
            }
            else
            {
                var file = Path.GetFileNameWithoutExtension(mine).TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
                var folder = mine.StartsWith(Theirs, StringComparison.OrdinalIgnoreCase) ? mine[Theirs.Length..(mine.LastIndexOf('/') + 1)] : "charts/";
                given[mine] = known = folder == "media/" ? edit.Medium(bytes, Path.GetExtension(mine), package.ContentType(mine)) : edit.Add($"{Own}{folder}{file}1{Path.GetExtension(mine)}", package.ContentType(mine), bytes);
            }
            Relate(edit, known, Links(mine), given);
            return known;
        }
    }
}
