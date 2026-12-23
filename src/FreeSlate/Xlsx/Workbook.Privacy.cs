using System.Xml.Linq;
using FreeSlate.Xlsx;

namespace FreeSlate;

// What the files of a workbook say of the people who worked on it, and leaving that out.
public sealed partial class Workbook
{
    /// <summary>
    /// Whether every file the workbook is saved to leaves out who worked on it (Excel's option "Remove personal information
    /// from file properties on save", RemovePersonalInformation): the author, the one who saved it last, the manager and the
    /// company are empty there, the authors of notes and comments and who refreshed a pivot table last are called "Author",
    /// and the folder it was saved in last is not named. The title, the subject and what the notes say stay, with a name in
    /// front of a note's text. The opened workbook keeps the names. One that comes with the option and is not changed is saved
    /// as it came. The history of a shared workbook names its users all the same (measured), and a workbook with the option is not shared.
    /// </summary>
    public bool RemovesPersonalInformation
    {
        get => Setting("filterPrivacy", false);
        set => SetSetting("filterPrivacy", value, false);
    }

    /// <summary>Takes the people out of the parts about to be saved (measured part by part in what Excel saves).</summary>
    void LeaveOutPeople(Dictionary<string, byte[]?> parts)
    {
        // The properties stay as empty elements, where the file has them.
        Clean("/", "core-properties", root => Empty(root, "creator") | Empty(root, "lastModifiedBy"));
        Clean("/", "extended-properties", root => Empty(root, "Manager") | Empty(root, "Company"));
        Clean(part, "pivotCacheDefinition", root =>
        {
            if (root.Attribute("refreshedBy") is not { } name || name.Value == Somebody)
                return false;
            name.Value = Somebody;
            return true;
        });
        Clean(part, "person", root =>
        {
            var any = root.HasElements;
            root.RemoveNodes();
            return any;
        });
        foreach (var sheet in sheets.Where(s => s.Part != null))
        {
            Clean(sheet.Part!, "comments", root =>
            {
                var any = false;
                foreach (var author in root.Elements().Where(e => e.Name.LocalName == "authors").Elements())
                {
                    // The note that stands for a thread of comments names the thread there.
                    if (author.Value.StartsWith("tc=", StringComparison.Ordinal))
                        continue;
                    any |= author.Value != Somebody;
                    author.Value = Somebody;
                }
                return any;
            });
            Clean(sheet.Part!, "threadedComment", root =>
            {
                var any = false;
                foreach (var person in root.Descendants().Attributes().Where(a => a.Name.LocalName is "personId" or "mentionpersonId"))
                {
                    any |= person.Value != Nobody;
                    person.Value = Nobody;
                }
                return any;
            });
        }
        if ((parts.GetValueOrDefault(part) ?? Package.ReadBytes(part)) is var workbook && workbook.AsSpan().IndexOf("absPath"u8) >= 0)
        {
            using var stream = new MemoryStream(workbook, false);
            var document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
            document.Root!.Descendants().Where(e => e.Name.LocalName == "absPath").Select(e => e.Ancestors().FirstOrDefault(a => a.Name.LocalName == "AlternateContent") ?? e).ToList().ForEach(e => e.Remove());
            parts[part] = PackageParts.Bytes(document);
        }

        void Clean(string source, string kind, Func<XElement, bool> change)
        {
            foreach (var relationship in Package.Relationships(source).Where(r => r.Is(kind) && !r.External && Package.Exists(r.Target)))
            {
                var bytes = parts.TryGetValue(relationship.Target, out var changed) ? changed : Package.ReadBytes(relationship.Target);
                if (bytes == null)
                    continue;
                XDocument document;
                try
                {
                    using var stream = new MemoryStream(bytes, false);
                    document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                }
                catch (System.Xml.XmlException)
                {
                    continue;
                }
                if (change(document.Root!))
                    parts[relationship.Target] = PackageParts.Bytes(document);
            }
        }

        static bool Empty(XElement root, string name)
        {
            if (Named(root, name) is not { Value.Length: > 0 } element)
                return false;
            element.Value = "";
            return true;
        }
    }

    /// <summary>What somebody is called in a file: by the name, or as everybody is where people are left out. For writers that do not go by the parts.</summary>
    internal string? Person(string? name) => RemovesPersonalInformation && !string.IsNullOrEmpty(name) ? Somebody : name;

    // What Excel in English calls everybody then ("Autor" in German), and the person of every comment.
    const string Somebody = "Author", Nobody = "{00000000-0000-0000-0000-000000000000}";
}
