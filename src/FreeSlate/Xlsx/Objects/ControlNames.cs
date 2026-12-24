using System.Globalization;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The names of the ActiveX controls of a sheet. In a workbook with macros each is a member of the sheet's module, which has a line the editor does not show for every
/// one: <c>Attribute VB_Control = "CommandButton1, 1, 0, MSForms, CommandButton"</c>, with the name, the number of the object on the sheet, its place among the controls,
/// the library and the class (read from the modules in 27 workbooks of the collections). The lines come, change and go with the controls.
/// </summary>
static class ControlNames
{
    const string Line = "VB_Control";

    /// <summary>The longest name, as in dialogs.</summary>
    const int Longest = 40;

    /// <summary>The name of a new control: its kind and the first number that no object of the sheet has with it.</summary>
    public static string Free(Worksheet sheet, VbaControlKind kind)
    {
        var there = Names(sheet);
        for (var number = 1; ; number++)
        {
            var name = kind.ToString() + number.ToString(CultureInfo.InvariantCulture);
            if (!there.Contains(name))
                return name;
        }
    }

    /// <summary>The name of a copy: that of the control where nothing on the sheet has it, else one as a new control gets (not measured: the Excel at hand starts none).</summary>
    public static string OfCopy(Worksheet sheet, string name, VbaControlKind kind) => !Names(sheet).Contains(name) ? name : Free(sheet, kind == VbaControlKind.Other ? VbaControlKind.CommandButton : kind);

    static HashSet<string> Names(Worksheet sheet) => new(sheet.Drawings.SelectMany(All).Select(d => d.Name), StringComparer.OrdinalIgnoreCase);

    static IEnumerable<SheetDrawing> All(SheetDrawing drawing) => drawing.Kind == DrawingKind.Group ? drawing.Members.SelectMany(All).Prepend(drawing) : [drawing];

    /// <summary>Refuses a name no control can have, or that another object of the sheet has: it is a word of the sheet's module.</summary>
    public static void Check(Worksheet sheet, string name)
    {
        if (!VbaProject.IsName(name, Longest, System.Text.Encoding.Unicode))
            throw new InvalidOperationException($"'{name}' cannot be the name of a control: it has to begin with a letter, to hold letters, digits and underscores alone, {Longest} at most, and to be no word of the language.");
        if (Names(sheet).Contains(name))
            throw new InvalidOperationException($"The sheet {sheet.Name} has an object {name} already.");
    }

    // ---------------------------------------------------------------- the lines of the module

    static List<(string Name, string Value)>? Lines(Worksheet sheet) => sheet.Module?.Head;

    /// <summary>Whether a line is about the control with a name.</summary>
    static bool Tells((string Name, string Value) line, string name) => line.Name == Line && line.Value.Trim('"').Split(',') is [var told, ..] && told.Trim().Equals(name, StringComparison.OrdinalIgnoreCase);

    /// <summary>Tells the sheet's module of a control that is new on the sheet.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="name">The control's name.</param>
    /// <param name="id">The number of its object.</param>
    /// <param name="kind">What it is; one of another library is not told of, for its class has no name here.</param>
    public static void Came(Worksheet sheet, string name, int id, VbaControlKind kind)
    {
        if (kind == VbaControlKind.Other || Lines(sheet) is not { } lines || lines.Exists(l => Tells(l, name)) || !VbaProject.IsName(name, Longest, System.Text.Encoding.Unicode))
            return;
        var place = lines.Where(l => l.Name == Line).Select(l => l.Value.Split(',') is [_, _, var order, ..] && int.TryParse(order, NumberStyles.AllowLeadingWhite, CultureInfo.InvariantCulture, out var number) && number is >= 0 and < int.MaxValue ? number + 1 : 0).DefaultIfEmpty().Max();
        lines.Insert(lines.FindLastIndex(l => l.Name == Line) is >= 0 and var last ? last + 1 : lines.Count,
            (Line, string.Create(CultureInfo.InvariantCulture, $"\"{name}, {id % LegacyDrawing.Block}, {place}, MSForms, {kind}\"")));
        // The class is one of a library the project has to refer to.
        sheet.Module!.Project.RefersToForms();
    }

    /// <summary>Tells it of one that is gone.</summary>
    public static void Went(Worksheet sheet, string name) => Lines(sheet)?.RemoveAll(l => Tells(l, name));

    /// <summary>Tells it of one with another name.</summary>
    public static void Became(Worksheet sheet, string before, string name)
    {
        if (Lines(sheet) is not { } lines || lines.FindIndex(l => Tells(l, before)) is not (>= 0 and var at))
            return;
        if (VbaProject.IsName(name, Longest, System.Text.Encoding.Unicode))
            lines[at] = (Line, "\"" + name + lines[at].Value[lines[at].Value.IndexOf(',')..]);
        else
            lines.RemoveAt(at);
    }
}
