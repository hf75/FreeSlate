using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Xlsx.Vba;

namespace XlsxCheck.Vba;

/// <summary>
/// Counts the members of Excel's objects by type: those that work, those that take what they are given and change nothing here, those that say by
/// error 445 that they are not done, and those nobody has described yet, which the listing of the library alone knows.
/// </summary>
public sealed class VbaMembersCommand : ICheckCommand
{
    public string Name => "vba-members";

    public string Help => "vba-members [type…] [--all]        the members of Excel's objects by type: working, harmless, refused, missing; --all names those that do not work, and the types nobody has described";

    public int Run(List<string> words, List<string> options)
    {
        // The events of an object count for themselves: they are raised by the engine or never.
        var all = (Types: 0, Members: 0, Works: 0, Harmless: 0, Refused: 0, Missing: 0, Events: 0);
        foreach (var library in new[] { ExcelLibrary.Library, OfficeLibrary.Library, ProjectLibrary.Library, FormsLibrary.Library })
        {
            var said = library.Check();
            foreach (var line in said)
                Console.WriteLine($"{library.Name}: {line}");
            var bare = new List<string>();
            foreach (var type in library.Types.SelectMany(t => t.All).OrderBy(t => t.Name, StringComparer.OrdinalIgnoreCase))
            {
                if (words.Count > 0 && !words.Exists(w => type.Name.Equals(w, StringComparison.OrdinalIgnoreCase)))
                    continue;
                var members = type.Members;
                var by = members.ToLookup(m => m.Support);
                var (works, harmless, refused, missing) = (by[VbaSupport.Works].Count(), by[VbaSupport.Harmless].Count(), by[VbaSupport.Refused].Count(), by[VbaSupport.Missing].Count());
                all = (all.Types + 1, all.Members + members.Count, all.Works + works, all.Harmless + harmless, all.Refused + refused, all.Missing + missing, all.Events + type.Events.Count);
                if (missing == members.Count && missing > 0)
                    bare.Add($"{type.Name} ({missing})");
                if (missing < members.Count || words.Count > 0)
                    Console.WriteLine($"{library.Name}.{type.Name}: {members.Count} members, {works} working, {harmless} harmless, {refused} refused, {missing} missing");
                if (!options.Contains("--all") && words.Count == 0)
                    continue;
                if (refused > 0)
                    Console.WriteLine("  refused: " + string.Join(", ", by[VbaSupport.Refused].Select(m => m.Name)));
                if (missing > 0 && missing < members.Count | words.Count > 0)
                    Console.WriteLine("  missing: " + string.Join(", ", by[VbaSupport.Missing].Select(m => m.Name)));
                var lacking = members.Where(m => m.IsSupported && m.Lacking != 0).Select(m => m.Name).ToList();
                if (lacking.Count > 0)
                    Console.WriteLine("  only read or only set here: " + string.Join(", ", lacking));
            }
            if (options.Contains("--all") && words.Count == 0 && bare.Count > 0)
                Console.WriteLine($"{library.Name}, not described: {string.Join(", ", bare)}");
        }
        Console.WriteLine($"vba-members: {all.Types} types, {all.Members} members, {all.Works} working, {all.Harmless} harmless, {all.Refused} refused, {all.Missing} missing");
        return 0;
    }
}
