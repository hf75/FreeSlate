using FreeSlate.Vba;

namespace XlsxCheck.Vba;

/// <summary>Programs and the objects of a host: every way a program can name a member, by the small model of <see cref="PlantLibrary"/>.</summary>
public sealed class MachineObjects : SmallSteps
{
    public override string Name => "vba-objects";

    sealed class PlantHost : IVbaHost
    {
        public string Printed = "";
        public string? Answer;
        public bool Later;

        public void Print(string text, bool endsLine) => Printed += text + (endsLine ? "\n" : "");

        public async ValueTask<string?> AskText(VbaQuestion question)
        {
            if (Later)
                await Task.Delay(1);
            return Answer == "" ? question.Default : Answer;
        }

        public VbaObject? CreateObject(string className, string server) => className == "Tanks.Spare" ? new TankObject(new Tank(new Plant(), "Spare", 1, 10)) : null;
    }

    Plant plant = new();
    PlantHost host = new();

    VbaMachine Machine(params (VbaModuleKind Kind, string Name, string Code)[] modules)
    {
        var project = new VbaProject("Checks");
        foreach (var (kind, name, code) in modules)
            project.Add(kind, name, code);
        (plant, host) = (new Plant(), new PlantHost());
        var machine = new VbaMachine(project, host) { StepLimit = 1_000_000 };
        machine.Add(PlantLibrary.Library, new PlantObject(plant));
        return machine;
    }

    /// <summary>What the lines of a function give that puts its answers into the text s.</summary>
    string Try(string lines, string declarations = "")
    {
        var machine = Machine((VbaModuleKind.Standard, "Module1", $"Option Explicit\n{declarations}\nFunction F()\nDim s\n{lines}\nF = s\nEnd Function"));
        try
        {
            return machine.Run("F");
        }
        catch (VbaException e)
        {
            return $"error {e.Number}: {e.Message}";
        }
        catch (VbaCompileException e)
        {
            return "not compiled: " + e.Message;
        }
    }

    public override void Run(string folder)
    {
        Is("the description of the model", "", string.Join("; ", PlantLibrary.Library.Check()));
        Named();
        Arguments();
        Values();
        Kinds();
        Events();
        Waiting();
        Lists();
        FromOutside();
    }

    const string Two = "Dim t As Tank, u As Tank: Set t = Tanks.Add(\"North\", tkOil, 50): Set u = Tanks.Add(Name:=\"South\")\n";

    void Named()
    {
        Is("a global member, a collection, a method", "2 North 50 2", Try(Two + "s = Tanks.Count & \" \" & Tanks(1).Name & \" \" & Tanks(\"north\").Capacity & \" \" & Tanks.Item(1).Kind"));
        Is("named arguments and what is left out", "South 1 100", Try(Two + "s = u.Name & \" \" & u.Kind & \" \" & u.Capacity"));
        Is("named from the library", "Plant", Try("s = Tanks_()\n", "Function Tanks_(): Tanks_ = Tanks.Application_: End Function".Replace("Tanks.Application_", "Name")));
        Is("declared late", "North 50", Try("Dim t As Object, c As Object: Set c = Tanks: Set t = c.Add(\"North\", , 50): s = t.Name & \" \" & t.Capacity"));
        Is("as a Variant", "North", Try("Dim v: Set v = Tanks.Add(\"North\"): s = v.Name"));
        Is("no such member, declared late", "error 438: Object doesn't support this property or method", Try("Dim t As Object: Set t = Tanks.Add: t.Weight = 5"));
        Is("no such member, declared", "not compiled: Module1, line 5: There is no member Weight.", Try("Dim t As Tank: Set t = Tanks.Add: t.Weight = 5"));
        Is("a member that is only named", "error 445: Object doesn't support this action: Tank.Paint is not done here.", Try("Dim t As Tank: Set t = Tanks.Add: t.Paint 5"));
        Is("one of the global object", "error 445: Object doesn't support this action: Application.International is not done here.", Try("s = International(5)"));
        Is("With", "North 50 True", Try("With Tanks.Add(\"North\", , 50): .Fill 5: s = .Name & \" \" & .Capacity & \" \" & (.Level = 5): End With"));
        Is("brackets", "North", Try(Two + "t.Name = \"Tank X\": s = [Tank X].Name: [Tank X].Name = \"North\": s = Tanks(1).Name"));
        Is("brackets of nothing", "Error 2029", Try("s = CStr([Nothing here])"));
        Is("constants", "2 -4000 16 2", Try("s = tkOil & \" \" & TankKind.tkAcid & \" \" & tkMostTanks & \" \" & Tanks.tkOil".Replace("Tanks.tkOil", "TankKind.tkOil")));
        Is("the library's name", "Plant South", Try(Two + "s = Application.Name & \" \" & Application.ActiveTank.Name"));
        Is("a type by its library", "North", Try(Two + "Dim x As Tanks.Tank: Set x = t: s = x.Name"));
        Is("TypeOf and TypeName", "True False True Tank Nothing", Try(Two + "Dim o As Object: Set o = t: s = (TypeOf o Is Tank) & \" \" & (TypeOf o Is Valve) & \" \" & (TypeOf o Is Object) & \" \" & TypeName(o): Set t = Nothing: s = s & \" \" & TypeName(t)"));
        Is("Is asks what an object stands for", "True False True", Try(Two + "s = (t Is Tanks(1)) & \" \" & (t Is u) & \" \" & (u Is ActiveTank)"));
        Is("a type that does not fit", "error 13: Type mismatch", Try(Two + "Dim v As Valve, o As Object: Set o = t: Set v = o"));
        Is("Nothing's members", "error 91: Object variable or With block variable not set", Try("Dim t As Tank: s = t.Name"));
        Is("CallByName", "North 5 True", Try(Two + "s = CallByName(t, \"Name\", VbGet): CallByName t, \"Fill\", VbMethod, 5: s = s & \" \" & CallByName(t, \"level\", VbGet): CallByName t, \"Neighbor\", VbSet, u: s = s & \" \" & (t.Neighbor Is u)"));
        Is("CreateObject", "Spare", Try("s = CreateObject(\"Tanks.Spare\").Name"));
        Is("CreateObject of nothing", "error 429: ActiveX component can't create object", Try("s = CreateObject(\"Tanks.Other\").Name"));
        Is("New of what cannot be made", "not compiled: Module1, line 5: No program can make an object of the type Tank.", Try("Dim t As New Tank: s = t.Name"));
    }

    void Arguments()
    {
        Is("a property with arguments", "5 6 5", Try(Two + "t.Reading(1) = 5: t.Reading(1, 2) = 6: s = t.Reading(1) & \" \" & t.Reading(1, 2) & \" \" & t.Reading(Column:=1, Row:=1)"));
        Is("arguments of the default member", "7 8", Try(Two + "t(1, 2) = 7: t(2) = 8: s = t(1, 2) & \" \" & t.Item(2, 1)"));
        Is("behind a member without parameters", "9", Try(Two + "Cells(3, 1) = 9: s = Cells(3, 1)"));
        Is("behind one, on an object declared late", "9", Try(Two + "Dim o As Object: Set o = t.Application: o.Cells(3, 1) = 9: s = o.Cells(3, 1)"));
        Is("given ByRef", "10 0.2", Try(Two + "Dim l As Double, h: t.Fill 10: t.Measure l, h: s = l & \" \" & h"));
        Is("given ByRef to a Variant's member", "10 0.2", Try(Two + "Dim o As Object, l As Double, h: Set o = t: t.Fill 10: o.Measure l, h: s = l & \" \" & h"));
        Is("converted to what is declared", "12", Try(Two + "t.Fill \"12\": s = t.Level"));
        Is("not to be converted", "error 13: Type mismatch", Try(Two + "t.Fill \"much\""));
        Is("missing or not", "North North long North short", Try(Two + "s = t.Describe & \" \" & t.Describe(True) & \" \" & t.Describe(0)"));
        Is("one left out that is needed", "not compiled: Module1, line 6: The argument Amount is missing.", Try(Two + "t.Fill"));
        Is("one left out that is needed, declared late", "error 450: Wrong number of arguments or invalid property assignment", Try(Two + "Dim o As Object: Set o = t: o.Fill"));
        Is("too many", "not compiled: Module1, line 6: There are too many arguments, or a value is given to a property that takes none.", Try(Two + "t.Drain 5"));
        Is("too many, declared late", "error 450: Wrong number of arguments or invalid property assignment", Try(Two + "Dim o As Object: Set o = t: o.Drain 5"));
        Is("as many as one likes", "0 3", Try(Two + "s = t.Count & \" \" & t.Count(1, \"a\", Nothing)"));
        Is("a name nobody has", "not compiled: Module1, line 6: There is no parameter How.", Try(Two + "t.Fill 5, How:=True"));
        Is("a name nobody has, declared late", "error 448: Named argument not found", Try(Two + "Dim o As Object: Set o = t: o.Fill 5, How:=True"));
        Is("named, declared late", "5 True", Try(Two + "Dim o As Object: Set o = t: o.Fill FromTop:=True, Amount:=5: s = o.Level & \" \" & o.Fill(Amount:=1)"));
        Is("objects as arguments", "South 5", Try(Two + "u.Fill 5: s = Fullest(t, u).Name: u.Pump To:=t, Amount:=5: s = s & \" \" & t.Level"));
        Is("an object that is another", "error 13: Type mismatch", Try(Two + "Dim o As Object: Set o = Tanks: u.Pump o"));
    }

    void Values()
    {
        Is("the default member for the object", "5 6 True", Try(Two + "t.Fill 5: s = t: s = s & \" \" & (t + 1) & \" \" & (t = 5)"));
        Is("given a value without Set", "7", Try(Two + "t = 7: s = t.Level"));
        Is("a default member that gives nothing of the kind", "error 438: Object doesn't support this property or method", Try("Dim o As Object: Set o = Application: s = o + 1"));
        Is("Set of a property", "South True", Try(Two + "Set t.Neighbor = u: s = t.Neighbor.Name: Set t.Neighbor = Nothing: s = s & \" \" & (t.Neighbor Is Nothing)"));
        Is("a property that cannot be written", "not compiled: Module1, line 6: The property Capacity can only be read.", Try(Two + "t.Capacity = 5"));
        Is("arrays", "Variant() 1 2 5 9", Try(Two + "Dim a: t(1, 1) = 5: a = t.Readings: s = TypeName(a) & \" \" & LBound(a, 2) & \" \" & UBound(a) & \" \" & a(1, 1): a(2, 2) = 9: t.Readings = a: s = s & \" \" & t(2, 2)"));
        Is("For Each over objects", "North South ", Try(Two + "Dim x As Tank: For Each x In Tanks: s = s & x.Name & \" \": Next"));
        Is("For Each over values", "5 7 ", Try(Two + "Dim x: t(1, 1) = 5: t(2, 1) = 7: For Each x In t: s = s & x & \" \": Next"));
        Is("For Each over an array that is given", "1 2 3 ", Try(Two + "Dim x: For Each x In t.Valves: s = s & x & \" \": Next"));
        Is("For Each over what has nothing", "error 438: Object doesn't support this property or method", Try("Dim x: For Each x In Application: s = s & x: Next"));
        Is("parts", "False True 2", Try(Two + "s = t.Valves(2) & \" \": t.Valves(2).Turn: s = s & t.Valves(2) & \" \" & t.Valves(2).Number"));
        Is("an error with a text of the host's", "error 77: It failed.", Try(Two + "t.Fail 77"));
        Is("its source", "77 Tank It failed.", Try(Two + "On Error Resume Next: t.Fail 77: s = Err.Number & \" \" & Err.Source & \" \" & Err.Description"));
        Is("what an operation refuses", "1004 The tank does not want to.", Try(Two + "On Error Resume Next: t.Refuse: s = Err.Number & \" \" & Err.Description"));
        Is("an object as a value of a library's function", "5 True 1", Try(Two + "t.Fill 5: s = CStr(t) & \" \" & IsObject(t) & \" \" & Len(t)"));
    }

    void Kinds()
    {
        var machine = Machine(
            (VbaModuleKind.Class, "Meter", "Public WithEvents Watched As Tank\nPublic Log As String\nPrivate Sub Watched_Overflow(ByVal Amount As Double, Cancel As Boolean)\nLog = Log & \"over \" & Amount & \";\"\nCancel = Amount > 10\nEnd Sub\nPrivate Sub Watched_Changed()\nLog = Log & Watched.Level & \";\"\nEnd Sub"),
            (VbaModuleKind.Standard, "Module1", "Function F()\nDim m As New Meter, t As Tank\nSet t = Tanks.Add(\"A\", , 20)\nSet m.Watched = Tanks(1)\nt.Fill 15\nt.Fill 10\nt.Fill 50\nF = m.Log & t.Level\nSet m.Watched = Nothing\nt.Drain: t.Fill 1\nF = F & \" \" & m.Log\nEnd Function"));
        Is("events by WithEvents", "15;over 5;20;over 50;20 15;over 5;20;over 50;", (string)machine.Run("F"));
    }

    void Events()
    {
        var machine = Machine(
            (VbaModuleKind.Document, "ThisPlant", "Public Log\nPrivate Sub Application_TankAdded(ByVal Tank As Tank)\nLog = Log & \"new \" & Tank.Name & \";\"\nTank.Note = Me.Name\nEnd Sub\nPublic Function Twice(x)\nTwice = Quiet & x & x\nEnd Function"),
            (VbaModuleKind.Standard, "Module1", "Function F()\nTanks.Add \"A\"\nTanks.Add \"B\"\nF = ThisPlant.Log & Tanks(1).Note & ThisPlant.Twice(\"x\") & ThisPlant.Name\nEnd Function"));
        machine.Attach("ThisPlant", new PlantObject(plant));
        Is("events of a document's module", "new A;new B;PlantFalsexxPlant", (string)machine.Run("F"));
        Is("raised by the host", true, machine.Raise(new PlantObject(plant), "TankAdded", new TankObject(plant.Tanks[0])));
        Is("whether anyone listens", "True False", $"{machine.Handles(new PlantObject(plant), "TankAdded")} {machine.Handles(new PlantObject(plant), "Closed")}");
    }

    void Waiting()
    {
        const string Asks = "Function F()\nF = Ask(\"Which?\", \"none\") & Run(\"Module1.Inner\", 5)\nEnd Function\nFunction Inner(x)\nInner = \"(\" & Ask(\"And?\") & x & \")\"\nEnd Function";
        var machine = Machine((VbaModuleKind.Standard, "Module1", Asks));
        host.Answer = "";
        Is("a host that answers at once", "none(nothing5)", (string)machine.Run("F"));
        host.Later = true;
        Is("one that answers later", "none(nothing5)", (string)machine.RunAsync("F").AsTask().GetAwaiter().GetResult());
        Refused<InvalidOperationException>("one that answers later where the program cannot wait", () => machine.Run("F"));
        host.Later = false;
        host.Answer = null;
        Is("no answer, and it runs again", "False(False5)", (string)machine.Run("F"));
    }

    void Lists()
    {
        var tank = TankObject.Described;
        Is("a member as lists show it", "Fill(Amount As Double, [FromTop As Boolean = False]) As Boolean", tank.Find("fill")!.ToString());
        Is("what can be done with it", "Get, Let", tank.Find("Level")!.Kinds.ToString());
        Is("what is not done, and what is hidden", "False True", $"{tank.Find("Paint")!.IsSupported} {tank.Find("Refuse")!.IsHidden}");
        Is("events", "Overflow Changed", string.Join(' ', tank.RaisedEvents.Select(e => e.Name)));
        Is("an enumeration", "tkWater=1 tkOil=2 tkAcid=-4000", string.Join(' ', PlantLibrary.Library.Enumerations[0].Members.Select(m => $"{m.Name}={m.Value}")));
    }

    void FromOutside()
    {
        // A program of C# can work with the objects as one of VBA does.
        var tank = new TankObject(new Tank(new Plant(), "X", 1, 10));
        tank.Let("Reading", "five", 2, 3);
        Is("a member from C#", "five X", $"{(string)tank.Call("Reading", 2, 3)} {(string)tank.Call("Name")}");
        Refused<VbaException>("one there is not from C#", () => tank.Call("Weight"));
        var machine = Machine((VbaModuleKind.Standard, "Module1", "Function Twice(t As Tank, ByRef n)\nn = n * 2\nTwice = t.Name & n\nEnd Function"));
        VbaValue[] given = [tank, 4];
        Is("a procedure from C#, with an object", "X8 8", $"{(string)machine.Run("Twice", given)} {given[1]}");
    }
}
