using FreeSlate.Opc;
using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba;

/// <summary>
/// A dialog of a project ("UserForm"): a window with controls in it, as it was designed. Its code is that of the module it belongs to. Beside what the controls
/// have it has the properties of its window: "ShowModal", "StartUpPosition" (0 where Left and Top say, 1 over the program's window, 2 in the middle of the screen,
/// 3 where Windows puts it), "InsideWidth" and "InsideHeight".
/// </summary>
public sealed class VbaForm : VbaControl
{
    internal VbaForm(VbaModule module) : base(VbaControlKind.Form, null) => Module = module;

    /// <summary>The module that holds the dialog and its code.</summary>
    public VbaModule Module { get; }

    /// <summary>The designer a program works with; what it changes there is taken over when somebody reads the dialog.</summary>
    internal Dialogs.Dialog? Open { get; set; }

    /// <summary>The properties of the window, which stand in a text of their own.</summary>
    internal VbaFrame Frame = new();

    /// <summary>The storage of a new dialog, as large as the editor makes one.</summary>
    internal static CompoundStorage New(VbaModule module)
    {
        var form = new VbaForm(module);
        form.BeginHolder(235.5, 156);
        form.Frame["ClientLeft"] = "45";
        form.Frame["ClientTop"] = "435";
        form.Resized(form.Extent);
        form.Caption = module.Name;
        form["StartUpPosition"] = 1;
        return form.Write(module.Name);
    }

    /// <summary>The design of a dialog that belongs to no module (<see cref="Module"/> is null) and is never written: controls of some kinds, called C1, C2 …</summary>
    internal static VbaForm Of(double width, double height, IEnumerable<VbaControlKind> kinds)
    {
        var form = new VbaForm(null!);
        form.BeginHolder(width, height);
        form["StartUpPosition"] = 1;
        var count = 0;
        foreach (var kind in kinds)
            form.Add(kind, "C" + (++count).ToString(System.Globalization.CultureInfo.InvariantCulture));
        return form;
    }

    internal static VbaForm Read(VbaModule module, CompoundStorage designer)
    {
        var form = new VbaForm(module) { Frame = VbaFrame.Read(designer, module.Name, module.Project.Encoding) };
        form.ReadHolder(designer, 0);
        return form;
    }

    internal CompoundStorage Write(string name)
    {
        var output = WriteHolder(name);
        Frame.Name = Module.Name;
        output.Set(VbaFrame.Stream, Module.Project.Encoding.GetBytes(Frame.Write()));
        return output;
    }

    /// <summary>The window's text tells its size once more, in twips.</summary>
    internal void Resized((int X, int Y) size)
    {
        (Frame["ClientWidth"], Frame["ClientHeight"]) = (Twips(size.X), Twips(size.Y));
        static string Twips(int measure) => Math.Round(measure * 1440 / 2540.0).ToString(System.Globalization.CultureInfo.InvariantCulture);
    }
}
