using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The properties of a module as the window of properties beside the editor lists them (VBComponent.Properties): the name of a module, the instancing of a class, all a dialog has, and of the module behind a sheet or the workbook
/// what the object itself has: "VBComponents(Sheet.CodeName).Properties("Name")" is the text on the sheet's tab.
/// </summary>
sealed class ComponentPropertiesObject(Workbook book, ComponentObject component) : ProjectPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ComponentPropertiesObject>("Properties", t =>
    {
        t.Get("Count As Long", o => o.Names.Count);
        t.Get("Item(index) As Property", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.Names.Select(o.Of));
        t.Get("Parent As Object", o => o.Component);
        t.Get("Application As Application", o => new EditorProgramObject(o.Excel));
        t.Hide("Application");
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
    });

    public ComponentObject Component => component;

    public override VbaType Type => Described;

    public override object Identity => (component.Identity, "Properties");

    /// <summary>The object of the workbook a document's module belongs to.</summary>
    public VbaObject? Document
    {
        get
        {
            var module = component.Module;
            if (module.Kind != VbaModuleKind.Document)
                return null;
            if (Book.Module == module)
                return new WorkbookObject(Book);
            return Book.Sheets.FirstOrDefault(s => s.Module == module) is { } sheet ? Excel.ObjectOf(sheet) : null;
        }
    }

    public IReadOnlyList<string> Names
    {
        get
        {
            var module = component.Module;
            switch (module.Kind)
            {
                case VbaModuleKind.Class:
                    return ["Instancing", "Name"];
                case VbaModuleKind.Form:
                    return [.. component.Form.PropertyNames.Append("Height").Append("Width").Order(StringComparer.Ordinal)];
                case VbaModuleKind.Document when Document is { } document:
                    // What can be read without saying more; the names with an underscore are those the window of properties shows in brackets.
                    return ["_CodeName", .. document.Type.Members.Where(m => (m.Kinds & VbaMemberKinds.Get) != 0 && m is { IsHidden: false, IsSupported: true } && m.Parameters.All(p => p.IsOptional)).Select(m => m.Name).Distinct().Order(StringComparer.Ordinal)];
                default:
                    return ["Name"];
            }
        }
    }

    ComponentPropertyObject Of(string name) => new(Book, this, name);

    ComponentPropertyObject Find(VbaValue index)
    {
        var names = Names;
        return Of(names[ArgumentReading.Place(index, names.Count, i => names[i]) is >= 0 and var place ? place : throw ExcelErrors.OutOfRange()]);
    }
}

/// <summary>One of them.</summary>
sealed class ComponentPropertyObject(Workbook book, ComponentPropertiesObject all, string name) : ProjectPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ComponentPropertyObject>("Property", t =>
    {
        t.Get("Name As String", o => o.Name);
        t.Property("Value", o => o.Read(), (o, value) => o.Write(value));
        t.Default("Value");
        t.Get("Object As Object", o => o.Read() is { Kind: VbaKind.Object } value ? value : throw ExcelErrors.Mismatch());
        t.Set("Object As Object", (o, value) => o.Write(value));
        // None of them has a value for each of several places that could be told by numbers alone.
        t.Get("NumIndices As Integer", _ => VbaValue.Integer(0));
        t.Property("IndexedValue(Index1, [Index2], [Index3], [Index4])", (_, _) => throw ExcelErrors.Invalid(), (_, _, _) => throw ExcelErrors.Invalid());
        t.Get("Collection As Properties", o => o.All);
        t.Get("Parent As Properties", o => o.All);
        t.Get("Application As Application", o => new EditorProgramObject(o.Excel));
        t.Hide("Parent, Application");
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
    });

    ComponentPropertiesObject All => all;

    string Name => name;

    public override VbaType Type => Described;

    public override object Identity => (all.Identity, name);

    VbaValue Read()
    {
        var module = all.Component.Module;
        if (module.Kind == VbaModuleKind.Form)
        {
            var form = all.Component.Form;
            var root = Excel.DesignerOf(Book, form).Root;
            if (root.Type.Find(name) is { get: not null })
                return root.Call(name);
            return form[name] switch { bool yes => yes, int number => number, double number => number, string text => text, _ => default };
        }
        if (all.Document is { } document && name != "_CodeName")
            return document.Call(name);
        return name == "Instancing" ? module.IsExposed ? 2 : 1 : module.Name;
    }

    void Write(VbaValue value)
    {
        var module = all.Component.Module;
        if (name == "Name" && all.Document == null || name == "_CodeName")
        {
            all.Component.Rename(value);
            return;
        }
        if (module.Kind == VbaModuleKind.Form)
        {
            var form = all.Component.Form;
            var designer = Excel.DesignerOf(Book, form);
            try
            {
                switch (name)
                {
                    // Programs count the frame of the window in, the design has its inside.
                    case "Left":
                        form.Left = value.ToDouble() + 3.75;
                        designer.Told(name);
                        break;
                    case "Top":
                        form.Top = value.ToDouble() + 1.5;
                        designer.Told(name);
                        break;
                    case "Width":
                        form.Width = Math.Max(0, value.ToDouble() - Dialog.FrameWidth);
                        designer.Told("InsideWidth");
                        break;
                    case "Height":
                        form.Height = Math.Max(0, value.ToDouble() - Dialog.FrameHeight);
                        designer.Told("InsideHeight");
                        break;
                    default:
                        form[name] = value.Kind switch { VbaKind.String => value.ToText(), VbaKind.Boolean => value.ToBoolean(), VbaKind.Object => value.As<VbaPicture>() is { } picture ? picture.Data.ToArray() : null, _ => value.ToDouble() };
                        designer.Told(name);
                        break;
                }
            }
            catch (InvalidOperationException)
            {
                throw new VbaException(380, "Invalid property value.");
            }
            Excel.ProjectChanged(Book);
            return;
        }
        if (all.Document is { } document)
        {
            document.Let(name, value);
            return;
        }
        // Whether other projects may use the class (2, PublicNotCreatable) or not (1, Private).
        module.IsExposed = value.ToInt32() switch { 1 => false, 2 => true, _ => throw new VbaException(380, "Invalid property value.") };
        Excel.ProjectChanged(Book);
    }
}
