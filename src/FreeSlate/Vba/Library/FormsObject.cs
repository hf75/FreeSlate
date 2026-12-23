using FreeSlate.Vba.Compiling;

namespace FreeSlate.Vba.Library;

/// <summary>UserForms: the dialogs of the program that are loaded.</summary>
sealed class FormsObject(VbaMachine machine) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<FormsObject>("Object", t =>
    {
        t.Method("Item(Index As Long) As Object", (o, a) => a[0].bits >= 0 && a[0].bits < o.machine.LoadedForms.Count ? o.machine.Seen(o.machine.LoadedForms[(int)a[0].bits]) : throw VbaErrors.Raise(VbaErrors.Subscript), "A loaded dialog by its number, from 0.");
        t.Method("Add(Name As String) As Object", async (o, a) => await o.Add(a[0].Characters), "Makes and loads a dialog by the name of its class.");
        t.Get("Count As Long", o => o.machine.LoadedForms.Count, "How many dialogs are loaded.");
        t.Each(o => o.machine.LoadedForms.ToArray().Select(o.machine.Seen));
        t.Default("Item");
        t.Extensible();
    });

    readonly VbaMachine machine = machine;

    public override VbaType Type => Described;

    async ValueTask<VbaValue> Add(string name)
    {
        if (machine.Program.Find(name) is not { CreateBase: not null } module)
            throw VbaErrors.Raise(VbaErrors.ObjectRequired);
        var form = await machine.CreateAsync(module.Name);
        if (form is VbaInstance { Base: IVbaForm loaded })
            await loaded.Load();
        return form;
    }

    // ---- The module of the library

    /// <summary>The members of VBA's class Global, which programs call without an object.</summary>
    public static void DescribeGlobal(VbaModuleBuilder m)
    {
        m.Sub("Load(Object As Object)", async a => await FormOf(a).Load(), "Makes a dialog without showing it.");
        m.Sub("Unload(Object As Object)", async a => await FormOf(a).Unload(), "Closes a dialog and forgets what was entered.");
        m.Get("UserForms As Object", a => new FormsObject(a.Machine), "The dialogs that are loaded.");
    }

    static IVbaForm FormOf(in VbaArguments a)
    {
        if (a[0].IsNothing)
            throw VbaErrors.Raise(VbaErrors.ObjectNotSet);
        // Error$(361) knows no text; these two give one (measured).
        return a[0].As<IVbaForm>() ?? throw new VbaException(361, "Can't load or unload this object");
    }
}
