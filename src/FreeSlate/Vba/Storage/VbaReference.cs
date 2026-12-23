using System.Globalization;

namespace FreeSlate.Vba;

/// <summary>What a reference of a project leads to.</summary>
public enum VbaReferenceKind
{
    /// <summary>A library of types: "Microsoft Office 16.0 Object Library".</summary>
    Library,

    /// <summary>
    /// A library of controls for dialogs and sheets ("Microsoft Forms 2.0 Object Library"): Office's editor makes a second one of it,
    /// in which every control has what its container adds, and the project refers to both.
    /// </summary>
    Controls,

    /// <summary>The project of another file, whose macros it calls.</summary>
    Project,
}

public sealed partial record VbaReference
{
    /// <summary>The library of the dialogs and controls of Office ("MSForms").</summary>
    internal static readonly Guid Forms = new("0D452EE1-E08F-101A-852E-02608C4D0BB4");

    public VbaReferenceKind Kind { get; init; }

    /// <summary>The identifier of the library, by which the system finds it; empty for a project.</summary>
    public Guid Library => Parts is [var head, ..] && head.Length > 3 && Guid.TryParse(head.AsSpan(3), out var id) ? id : Guid.Empty;

    /// <summary>The version of the library, or of the other project as it was when the reference was made.</summary>
    public (int Major, int Minor) Version
    {
        get
        {
            if (Kind == VbaReferenceKind.Project)
                return ProjectVersion;
            var numbers = Parts.ElementAtOrDefault(1)?.Split('.') ?? [];
            return (Number(0), Number(1));
            int Number(int at) => int.TryParse(numbers.ElementAtOrDefault(at), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var number) ? number : 0;
        }
    }

    /// <summary>Where the library or the other project lay when the project was saved.</summary>
    public string Path => Kind == VbaReferenceKind.Project ? Id.Length > 3 ? Id[3..] : "" : Parts.ElementAtOrDefault(3) ?? "";

    /// <summary>What the editor's list of references calls the library; the name for a project.</summary>
    public string Title => Kind == VbaReferenceKind.Project ? Name : string.Join('#', Parts.Skip(4));

    /// <summary>The path of the other project as seen from the file.</summary>
    internal string RelativeId { get; init; } = "";

    internal (int Major, int Minor) ProjectVersion { get; init; }

    /// <summary>What the file says of the library the editor made of one of controls.</summary>
    internal ExtendedLibrary? Extended { get; init; }

    /// <param name="Twiddled">The identifier of a form in between, which newer files leave empty.</param>
    /// <param name="Name">The name of the extended library; null where the file has none.</param>
    /// <param name="Id">Its identifier.</param>
    /// <param name="Source">The library it was made of.</param>
    /// <param name="Cookie">A number that tells several made of the same one apart.</param>
    /// <param name="Original">Whether the file names the library it was made of by an identifier of its own (which then is <see cref="VbaReference.Id"/>).</param>
    internal sealed record ExtendedLibrary(string Twiddled, string? Name, string Id, Guid Source, uint Cookie, bool Original);

    string[] Parts => Kind == VbaReferenceKind.Project ? [] : Id.Split('#');

    /// <summary>A reference to a library of types.</summary>
    /// <param name="name">The name its members are called by ("Scripting").</param>
    /// <param name="library">Its identifier, by which the system knows where it lies.</param>
    /// <param name="major">Its version.</param>
    /// <param name="minor">Its version behind the point.</param>
    /// <param name="title">What the editor's list calls it.</param>
    /// <param name="path">Where it lies, where that is known.</param>
    public static VbaReference To(string name, Guid library, int major, int minor, string title = "", string path = "") =>
        new(name, string.Create(CultureInfo.InvariantCulture, $@"*\G{library.ToString("B").ToUpperInvariant()}#{major:x}.{minor:x}#0#{path.Replace("#", "")}#{title}"));

    /// <summary>A reference to the project of another file, which the file has to have been saved with.</summary>
    /// <param name="name">The name of that project.</param>
    /// <param name="path">Where the file lies.</param>
    public static VbaReference ToProject(string name, string path) => new(name, @"*\C" + path) { Kind = VbaReferenceKind.Project, RelativeId = @"*\C" + path };
}
