namespace FreeSlate.Vba.Syntax;

/// <summary>
/// How names are spelled. Case does not count in the language, but the editor writes a name in one way throughout a project (measured): as its last declaration does, whatever is declared
/// there, in all modules and procedures alike; one that nobody declares as a library spells it, and any other as it stands last.
/// </summary>
sealed class Spellings
{
    readonly Dictionary<string, string> declared = new(StringComparer.OrdinalIgnoreCase), seen = new(StringComparer.OrdinalIgnoreCase), known = new(StringComparer.OrdinalIgnoreCase);

    public void Declare(string name) => declared[name] = name;

    public void See(string name) => seen[name] = name;

    /// <summary>A name of a library: the first that has it counts.</summary>
    public void Know(string name) => known.TryAdd(name, name);

    public string Of(string name) => declared.TryGetValue(name, out var spelled) || known.TryGetValue(name, out spelled) || seen.TryGetValue(name, out spelled) ? spelled : name;
}
