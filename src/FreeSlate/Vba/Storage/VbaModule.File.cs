using System.Globalization;
using FreeSlate.Opc;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

// What the file knows of a module beside its code.
public sealed partial class VbaModule
{
    const string Base = "VB_Base", GlobalNames = "VB_GlobalNameSpace", Creatable = "VB_Creatable", Predeclared = "VB_PredeclaredId", Exposed = "VB_Exposed",
        Derived = "VB_TemplateDerived", Customizable = "VB_Customizable", Text = "VB_Description", Help = "VB_HelpID";

    /// <summary>The class every class of a project is one of; without it none can be made an object of (measured: error 5, "Invalid procedure call or argument").</summary>
    const string OfClasses = "{FCFB3D2A-A0FA-1068-A738-08002B3371B5}";

    readonly List<VbaMember> members = [];

    /// <summary>What a new module says about itself.</summary>
    partial void Made()
    {
        IsExposed = Kind == VbaModuleKind.Document;
        if (Kind == VbaModuleKind.Class)
            Derive(OfClasses);
        else if (Kind == VbaModuleKind.Form)
            Derive(NewId() + NewId());
        static string NewId() => Guid.NewGuid().ToString("B").ToUpperInvariant();
    }

    /// <summary>Says which class the module's is one of: for a document the one its program has for it, for a dialog two of its own.</summary>
    internal void Derive(string classes)
    {
        Head.RemoveAll(h => h.Name == Base);
        Head.Insert(0, (Base, VbaSource.Quoted("0" + classes)));
    }

    /// <summary>What the object browser says about the module.</summary>
    public string Description { get; set; } = "";

    /// <summary>The topic of the project's help file that tells about it; 0 for none.</summary>
    public int HelpContextId { get; set; }

    /// <summary>
    /// Whether other projects that refer to this one may use the class (the property "Instancing" of the editor, "PublicNotCreatable");
    /// they can never make objects of it.
    /// </summary>
    public bool IsExposed { get; set; }

    /// <summary>Whether the module is marked as one nobody changes. Office's editor knows no such mark and does not heed it.</summary>
    internal bool IsReadOnly { get; set; }

    /// <summary>The lines about the module itself the file has beside those that the properties here say.</summary>
    internal List<(string Name, string Value)> Head { get; } = [];

    /// <summary>For a dialog what its designer keeps of it: the form with its controls.</summary>
    internal CompoundStorage? Designer { get; set; }

    /// <summary>The procedures and variables the project knows more of than the code says.</summary>
    public IReadOnlyList<VbaMember> Members => members.Where(m => m.Lines.Count > 0).ToList();

    /// <summary>
    /// What the project knows of a procedure or a variable of the module beside its code (case does not count): its description, the
    /// key of a macro. It stays with the name: where the code declares it no more, the file forgets it.
    /// </summary>
    public VbaMember Member(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        var member = members.Find(m => string.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase));
        if (member == null)
        {
            var declared = VbaSource.Declared(Code).Find(d => string.Equals(d.Name, name, StringComparison.OrdinalIgnoreCase));
            members.Add(member = new VbaMember(declared.Name ?? name) { IsVariable = declared.IsVariable });
        }
        return member;
    }

    /// <summary>Gives the module what the lines of its file say that the editor does not show.</summary>
    internal void Take(IEnumerable<VbaSource.Hidden> lines)
    {
        Head.Clear();
        members.Clear();
        foreach (var line in lines)
        {
            if (line.Member.Length > 0)
            {
                Member(line.Member).Add(line);
                continue;
            }
            switch (line.Name)
            {
                case "VB_Name": break;
                case Predeclared: HasDefaultInstance = True(line.Value); break;
                case Exposed: IsExposed = True(line.Value); break;
                case Text: Description = VbaSource.Untold(line.Value); break;
                case Help: HelpContextId = int.TryParse(line.Value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var topic) ? topic : 0; break;
                default: Head.Add((line.Name, line.Value)); break;
            }
        }
        static bool True(string value) => string.Equals(value, "True", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Takes over what another module is beside its name and code.</summary>
    internal void Take(VbaModule other)
    {
        Take(other.Lines);
        Head.AddRange(other.Head);
        (Description, HelpContextId, HasDefaultInstance, IsExposed, IsReadOnly, Designer) = (other.Description, other.HelpContextId, other.HasDefaultInstance, other.IsExposed, other.IsReadOnly, other.Designer);
    }

    /// <summary>The lines of the procedures and variables.</summary>
    internal VbaSource.Hidden[] Lines => members.SelectMany(m => m.Lines).ToArray();

    /// <summary>The text of the module as the file has it, the lines the editor does not show with it.</summary>
    /// <param name="tells">Which of the lines about the module itself, by what they say; null for all of them.</param>
    internal string Source(Func<string, bool>? tells = null)
    {
        // Such lines in the code itself say what they say in a file; those about the module are the properties' matter.
        var (own, code) = VbaSource.Split(Code);
        var lines = Lines.Where(l => !own.Exists(o => Same(o.Member, l.Member) && Same(o.Name, l.Name))).Concat(own.Where(o => o.Member.Length > 0)).ToList();
        return string.Concat(Heading().Where(h => tells?.Invoke(h.Name) != false).Select(h => new VbaSource.Hidden("", "", h.Name, h.Value).ToString())) + VbaSource.Join(code, lines);
        static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    }

    IEnumerable<(string Name, string Value)> Heading()
    {
        yield return ("VB_Name", VbaSource.Quoted(Name));
        if (Kind != VbaModuleKind.Standard)
        {
            if (Told(Base) is { } type)
                yield return (Base, type);
            yield return (GlobalNames, Told(GlobalNames) ?? "False");
            yield return (Creatable, Told(Creatable) ?? "False");
            yield return (Predeclared, HasDefaultInstance ? "True" : "False");
            yield return (Exposed, IsExposed ? "True" : "False");
            yield return (Derived, Told(Derived) ?? "False");
            yield return (Customizable, Told(Customizable) ?? (Kind == VbaModuleKind.Document ? "True" : "False"));
        }
        if (Description.Length > 0)
            yield return (Text, VbaSource.Told(Description));
        if (HelpContextId != 0)
            yield return (Help, HelpContextId.ToString(CultureInfo.InvariantCulture));
        foreach (var (name, value) in Head)
        {
            if (name is not (Base or GlobalNames or Creatable or Derived or Customizable) || Kind == VbaModuleKind.Standard)
                yield return (name, value);
        }
        string? Told(string name) => Head.Find(h => h.Name == name).Value;
    }
}
