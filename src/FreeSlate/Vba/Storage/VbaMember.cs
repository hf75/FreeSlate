using System.Globalization;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

/// <summary>
/// What a project knows of a procedure or a variable of one of its modules beside the code: the text and the key a user gave a macro,
/// which member of a class stands for its objects. Office's editor does not show it with the code.
/// </summary>
public sealed class VbaMember
{
    const string Text = "VB_Description", VariableText = "VB_VarDescription", Id = "VB_UserMemId", VariableId = "VB_VarUserMemId", Help = "VB_HelpID", VariableHelp = "VB_VarHelpID",
        Invoke = "VB_ProcData.VB_Invoke_Func";

    /// <summary>The group of functions a user's own ones are listed in.</summary>
    const int UserDefined = 14;

    readonly List<VbaSource.Hidden> lines = [];

    internal VbaMember(string name) => Name = name;

    /// <summary>The name of the procedure or variable.</summary>
    public string Name { get; }

    internal IReadOnlyList<VbaSource.Hidden> Lines => lines;

    internal void Add(VbaSource.Hidden line) => lines.Add(line);

    /// <summary>What the lists of macros and of functions say about it.</summary>
    public string Description
    {
        get => VbaSource.Untold(this[Text] ?? this[VariableText] ?? "");
        set => Set(Text, VariableText, value.Length > 0 ? VbaSource.Told(value) : null);
    }

    /// <summary>The topic of the help file that tells about it; 0 for none.</summary>
    public int HelpContextId
    {
        get => Number(this[Help] ?? this[VariableHelp]) is > 0 and var topic ? topic : 0;
        set => Set(Help, VariableHelp, value > 0 ? value.ToString(CultureInfo.InvariantCulture) : null);
    }

    /// <summary>Its number in the interface of its class; null where the project numbers it.</summary>
    public int? DispatchId
    {
        get => Number(this[Id] ?? this[VariableId]);
        set => Set(Id, VariableId, value?.ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>Whether the member stands for the object where only the object is named (number 0).</summary>
    public bool IsDefault
    {
        get => DispatchId == 0;
        set => DispatchId = value ? 0 : IsDefault ? null : DispatchId;
    }

    /// <summary>Whether it gives what "For Each" goes through (number -4).</summary>
    public bool IsEnumerator
    {
        get => DispatchId == -4;
        set => DispatchId = value ? -4 : IsEnumerator ? null : DispatchId;
    }

    /// <summary>The key that runs the macro together with Ctrl, a capital letter together with Shift too; null for none.</summary>
    /// <exception cref="InvalidOperationException">It is no letter: Excel takes no others.</exception>
    public char? ShortcutKey
    {
        get => Shortcut().Key;
        set => SetShortcut(value is null || char.IsLetter(value.Value) ? value : throw new InvalidOperationException("The key of a macro is a letter."), Shortcut().Category);
    }

    /// <summary>The number of the group the function is listed in: 14, the user's own ones, unless somebody chose another (1 for the financial ones …).</summary>
    public int Category
    {
        get => Shortcut().Category;
        set => SetShortcut(Shortcut().Key, value);
    }

    /// <summary>What a line of the file says of it ("VB_Description"), as it stands there: a text in quotation marks; null where there is none.</summary>
    public string? this[string attribute]
    {
        get => lines.Find(l => Same(l.Name, attribute)).Value;
        internal set
        {
            var at = lines.FindIndex(l => Same(l.Name, attribute));
            if (value == null)
                lines.RemoveAll(l => Same(l.Name, attribute));
            else if (at < 0)
                lines.Add(new VbaSource.Hidden(Name, lines.Count > 0 ? lines[0].Accessor : "", attribute, value));
            else
            {
                for (; at < lines.Count; at++)
                {
                    if (Same(lines[at].Name, attribute))
                        lines[at] = lines[at] with { Value = value };
                }
            }
        }
    }

    /// <summary>Whether it is a variable, whose lines have names of their own.</summary>
    internal bool IsVariable { get; set; }

    void Set(string name, string variable, string? value)
    {
        this[IsVariable ? name : variable] = null;
        this[IsVariable ? variable : name] = value;
    }

    /// <summary>One line holds both, as Excel writes it: the key or a space, "\n", the number of the group.</summary>
    (char? Key, int Category) Shortcut()
    {
        var text = VbaSource.Unquoted(this[Invoke] ?? "");
        var end = text.IndexOf(@"\n", StringComparison.Ordinal);
        return end <= 0 ? (null, UserDefined) : (text[0] == ' ' ? null : text[0], Number(text[(end + 2)..]) ?? UserDefined);
    }

    void SetShortcut(char? key, int category) =>
        this[Invoke] = key == null && category == UserDefined ? null : VbaSource.Quoted(string.Create(CultureInfo.InvariantCulture, $@"{key ?? ' '}\n{category}"));

    static int? Number(string? value) => int.TryParse(value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number) ? number : null;

    static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    public override string ToString() => Name;
}
