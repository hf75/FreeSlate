using System.Globalization;
using System.Text;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

// The names of projects and modules, as Office's editor takes them. Measured with the code names of sheets, which are the names of
// their modules: letters, digits and underscores, a letter first, 31 characters at most, no word of the language ("Date", "Len",
// "Print"; but "Name", "Property" and "Text" are none it minds), and none the project, a module of it or a library has.
public sealed partial class VbaProject
{
    /// <summary>The file the project belongs to; null for one that stands for itself.</summary>
    internal IVbaDocuments? Documents { get; set; }

    /// <summary>A name as it can be given to the project, one of its modules (<paramref name="owner"/>, which may have it already) or a new one.</summary>
    /// <exception cref="InvalidOperationException">It cannot.</exception>
    internal string Checked(string name, object? owner)
    {
        ArgumentNullException.ThrowIfNull(name);
        if (!IsName(name, owner == this ? LongestProject : LongestModule, VbaDirectory.TextOf(codePage)))
        {
            throw new InvalidOperationException($"'{name}' cannot be the name of a module or project: it has to begin with a letter, to hold letters, digits and underscores of the project's code page alone, "
                                                + $"{LongestModule} at most, and to be no word of the language.");
        }
        if (IsTaken(name, owner))
            throw new InvalidOperationException($"The project has a module, a library or its own name {name} already.");
        return name;
    }

    const int LongestModule = 31, LongestProject = 128;

    /// <summary>Whether a name can be a module's in some project.</summary>
    internal static bool IsName(string name) => IsName(name, LongestModule, Encoding.Unicode);

    /// <summary>Whether a new module can have a name.</summary>
    internal bool CanBeNamed(string name) => IsName(name, LongestModule, VbaDirectory.TextOf(codePage)) && !IsTaken(name, null);

    /// <summary>Whether a name is a legal one, leaving aside what else has it.</summary>
    internal static bool IsName(string name, int longest, Encoding encoding)
    {
        if (name.Length == 0 || name.Length > longest || Reserved.Contains(name))
            return false;
        for (var i = 0; i < name.Length; i++)
        {
            // Beyond ASCII whatever the code page has counts as a letter, also "€" and "²".
            if (!(char.IsAsciiLetter(name[i]) || name[i] >= 0x80 && !char.IsWhiteSpace(name[i]) || i > 0 && (char.IsAsciiDigit(name[i]) || name[i] == '_')))
                return false;
        }
        return encoding.GetString(encoding.GetBytes(name)) == name;
    }

    /// <summary>Whether something else than the owner has a name already: the project, a module, a library. The library of the language belongs to every project, and so does the program's own.</summary>
    internal bool IsTaken(string name, object? owner) =>
        owner != this && Same(name, this.name) || modules.Exists(m => m != owner && Same(name, m.Name)) || references.Exists(r => Same(name, r.Name) || r.Extended?.Name is { } made && Same(name, made))
        || Same(name, "VBA") || Documents != null && Same(name, Documents.Library);

    /// <summary>
    /// The name of a copy of a module: the number at the end one higher, with as many digits, as often as something has the name
    /// (measured: Data2 for a copy of Data1, Data1 for one of Data, Data12 for one of Data9 beside Data10 and Data11, Sheet008 for one of
    /// Sheet007).
    /// </summary>
    /// <returns>Null where that grows longer than a name can be; Excel does not copy such a sheet.</returns>
    internal string? NameOfCopy(string name)
    {
        var digits = name.Length;
        while (digits > 0 && char.IsAsciiDigit(name[digits - 1]))
            digits--;
        var (stem, width) = (name[..digits], name.Length - digits);
        var number = width == 0 ? System.Numerics.BigInteger.Zero : System.Numerics.BigInteger.Parse(name.AsSpan(digits), NumberStyles.None, CultureInfo.InvariantCulture);
        while (true)
        {
            var copy = stem + (++number).ToString("D" + Math.Max(width, 1).ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
            if (copy.Length > LongestModule)
                return null;
            if (!IsTaken(copy, null))
                return copy;
        }
    }

    /// <summary>The first name free of those a word and a number make.</summary>
    /// <param name="word">The word; "Sheet" stands in for one the code page does not know.</param>
    /// <param name="taken">Whether something outside the project has a name.</param>
    /// <param name="alone">Whether the word is a name also without a number.</param>
    internal string FreeName(string word, Func<string, bool> taken, bool alone = false)
    {
        if (!IsName(word + "1", LongestModule - 6, VbaDirectory.TextOf(codePage)))
            word = "Sheet";
        if (alone && !IsTaken(word, null) && !taken(word))
            return word;
        for (var number = 1; ; number++)
        {
            var name = word + number.ToString(CultureInfo.InvariantCulture);
            if (!IsTaken(name, null) && !taken(name))
                return name;
        }
    }

    static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    /// <summary>The words the language keeps for itself ([MS-VBAL] 3.3.5.2); none of them can be a name.</summary>
    static readonly HashSet<string> Reserved = new((
        "Call Case Close Const Declare DefBool DefByte DefCur DefDate DefDbl DefInt DefLng DefLngLng DefLngPtr DefObj DefSng DefStr DefVar Dim Do Else ElseIf End EndIf Enum Erase Event Exit For Friend "
        + "Function Get Global GoSub GoTo If Implements Input Let Lock Loop LSet Next On Open Option Print Private Public Put RaiseEvent ReDim Resume Return RSet Seek Select Set Static Stop Sub Type "
        + "Unlock Wend While With Write Rem Any As ByRef ByVal Each In New Shared Until WithEvents Optional ParamArray Preserve Spc Tab Then To AddressOf And Eqv Imp Is Like Mod Not Or TypeOf Xor "
        + "Abs CBool CByte CCur CDate CDbl CDec CInt CLng CLngLng CLngPtr CSng CStr CVar CVErr Date Debug DoEvents Fix Int Len LenB Me PSet Scale Sgn String Array Circle InputB LBound UBound "
        + "Boolean Byte Currency Double Integer Long LongLong LongPtr Single Variant True False Nothing Empty Null Attribute LineInput CDecl Decimal DefDec").Split(' '), StringComparer.OrdinalIgnoreCase);

    /// <summary>Adds a copy of a module, of this project or another, under a name of its own.</summary>
    internal VbaModule Copy(VbaModule module, string name)
    {
        var copy = new VbaModule(this, module.Kind, name, module.Code);
        copy.Take(module);
        modules.Add(copy);
        return copy;
    }

    /// <summary>Adds a reference to a library or another project.</summary>
    /// <exception cref="InvalidOperationException">The project, a module or another reference has its name, or refers to it already.</exception>
    public void AddReference(VbaReference reference)
    {
        ArgumentNullException.ThrowIfNull(reference);
        if (IsTaken(reference.Name, null) || reference.Library != Guid.Empty && references.Exists(r => r.Library == reference.Library))
            throw new InvalidOperationException($"The project refers to {reference.Name} already, or it or a module of it has the name.");
        references.Add(reference);
    }

    /// <summary>Takes a reference out; false where the project has none like it.</summary>
    public bool RemoveReference(VbaReference reference) => references.Remove(reference);

    partial void Removing(VbaModule module)
    {
        if (Documents?.Holds(module) == true)
            throw new InvalidOperationException($"The module {module.Name} stands behind a sheet or the workbook and goes with that alone.");
    }
}

public sealed partial class VbaModule
{
    void Rename(string value)
    {
        if (value == name)
            return;
        var before = Project.Checked(value, this) == value ? name : value;
        name = value;
        Project.Documents?.Renamed(this, before);
    }
}

/// <summary>The file a project belongs to, whose documents have modules: the workbook and its sheets.</summary>
interface IVbaDocuments
{
    /// <summary>The library of the program that opens the file, which its projects refer to without saying so ("Excel").</summary>
    string Library { get; }

    /// <summary>Whether a document stands before the module, so that this stays as long as the document does.</summary>
    bool Holds(VbaModule module);

    /// <summary>A module has another name now: a document that has it takes it over.</summary>
    void Renamed(VbaModule module, string before);
}
