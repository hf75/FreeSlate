using FreeSlate.Vba;

namespace XlsxCheck.Vba;

// An object model of a host as small as it can be and still have everything Excel's has: an application whose members need no name, a collection,
// a type of some thirty members, parts, events, enumerations. It shows how types are described (see VbaObject).

sealed class Tank(Plant plant, string name, int kind, double capacity)
{
    public Plant Plant => plant;
    public string Name = name;
    public readonly int Kind = kind;
    public readonly double Capacity = capacity;
    public double Level;
    public string Note = "";
    public Tank? Neighbor;
    public readonly Dictionary<(int Row, int Column), VbaValue> Readings = [];
    public readonly bool[] Valves = new bool[3];
}

sealed class Plant
{
    public string Name = "Plant";
    public bool Quiet;
    public Tank? Active;
    public readonly List<Tank> Tanks = [];

    public Tank Add(string? name, int kind, double capacity)
    {
        if (Tanks.Exists(t => t.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException($"There is a tank {name} already.");
        var tank = new Tank(this, name ?? $"Tank{Tanks.Count + 1}", kind, capacity);
        Tanks.Add(tank);
        return Active = tank;
    }
}

static class PlantLibrary
{
    public static readonly VbaLibrary Library = new("Tanks", l =>
    {
        l.Add(PlantObject.Described, TanksObject.Described, TankObject.Described, ValveObject.Described);
        l.Enum("TankKind", "tkWater = 1, tkOil, tkAcid = -4000");
        l.Constant("tkMostTanks", 16);
        l.Globals(PlantObject.Described);
    }, "Tanks for checks");
}

/// <summary>The application: what programs call without naming an object.</summary>
sealed class PlantObject(Plant plant) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<PlantObject>("Application", t =>
    {
        t.Get("Application As Application", o => o);
        t.Property("Name As String", o => o.Plant.Name, (o, v) => o.Plant.Name = v, "What the plant is called.");
        t.Property("Quiet As Boolean", o => o.Plant.Quiet, (o, v) => o.Plant.Quiet = v);
        t.Get("Tanks([Index]) As Object", (o, a) => a.Has(0) ? TanksObject.Item(o.Plant, a[0]) : new TanksObject(o.Plant));
        t.Get("ActiveTank As Tank", o => TankObject.Of(o.Plant.Active));
        t.Get("Cells As Tank", o => TankObject.Of(o.Plant.Active));
        t.Method("Fullest(First As Tank, [Second As Tank], ParamArray More) As Tank", (o, a) => TankObject.Of(a.From(0).Select(v => v.As<TankObject>()!.Tank).MaxBy(tank => tank.Level)));
        t.Method("Ask(Question As String, [Preset = \"nothing\"]) As Variant", async (o, a) => await a.Host.AskText(new VbaQuestion(a[0], "Plant", a[1], null, null)) is { } answer ? answer : false);
        t.Method("Run(Macro As String, ParamArray Arguments) As Variant", (o, a) => a.Machine.RunAsync(a[0], a.From(1)));
        t.Method("Quit", _ => throw new InvalidOperationException("The plant cannot be left."));
        t.Evaluate((o, name) => name.StartsWith("Tank", StringComparison.OrdinalIgnoreCase) ? TanksObject.Item(o.Plant, name) : VbaValue.Error(2029));
        t.Event("TankAdded(ByVal Tank As Tank)");
        t.Unsupported("""
            International([Index]) As Variant
            LanguageSettings As LanguageSettings
            OnRepeat(Text As String, Procedure As String)
            """);
    });

    public Plant Plant => plant;
    public override VbaType Type => Described;
    public override object Identity => plant;
}

sealed class TanksObject(Plant plant) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<TanksObject>("Tanks", t =>
    {
        t.Get("Count As Long", o => o.Plant.Tanks.Count);
        t.Get("Item(Index) As Tank", (o, a) => Item(o.Plant, a[0]));
        t.Method("Add([Name As String], [Kind As TankKind = tkWater], [Capacity As Double = 100]) As Tank", async (o, a) =>
        {
            var tank = new TankObject(o.Plant.Add(a.Has(0) ? (string)a[0] : null, a[1], a[2]));
            await a.Machine.RaiseAsync(new PlantObject(o.Plant), "TankAdded", tank);
            return tank;
        });
        t.Default("Item");
        t.Each(o => o.Plant.Tanks.Select(tank => new TankObject(tank)));
    });

    public static VbaValue Item(Plant plant, VbaValue index)
    {
        var tank = index.IsText ? plant.Tanks.Find(t => t.Name.Equals(index, StringComparison.OrdinalIgnoreCase)) : (int)index is >= 1 and var i && i <= plant.Tanks.Count ? plant.Tanks[i - 1] : null;
        return TankObject.Of(tank ?? throw new VbaException(9));
    }

    public Plant Plant => plant;
    public override VbaType Type => Described;
    public override object Identity => plant.Tanks;
}

sealed class TankObject(Tank tank) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<TankObject>("Tank", t =>
    {
        t.Get("Application As Application", o => new PlantObject(o.Tank.Plant));
        t.Get("Parent As Object", o => new TanksObject(o.Tank.Plant));
        t.Property("Name As String", o => o.Tank.Name, (o, v) => o.Tank.Name = v);
        t.Get("Kind As TankKind", o => o.Tank.Kind);
        t.Get("Capacity As Double", o => o.Tank.Capacity);
        t.Get("Level As Double", o => o.Tank.Level);
        t.Let("Level As Double", async (o, a, v) => await o.Raise(a, v));
        t.Get("Share As Double", o => o.Tank.Level / o.Tank.Capacity);
        t.Get("IsEmpty As Boolean", o => o.Tank.Level == 0);
        t.Property("Note", o => o.Tank.Note, (o, v) => o.Tank.Note = v);
        t.Get("Valves([Index])", (o, a) => a.Has(0) ? new ValveObject(o.Tank, a[0]) : VbaArray.Of(1, 2, 3));
        t.Get("Neighbor As Tank", o => Of(o.Tank.Neighbor));
        t.Set("Neighbor As Tank", (o, v) => o.Tank.Neighbor = v.As<TankObject>()?.Tank);
        t.Property("Reading(Row As Long, [Column As Long = 1]) As Variant", (o, a) => o.Tank.Readings.GetValueOrDefault((a[0], a[1])), (o, a, v) => o.Tank.Readings[(a[0], a[1])] = v);
        t.Property("Item([Row], [Column = 1])", (o, a) => a.Has(0) ? o.Tank.Readings.GetValueOrDefault((a[0], a[1])) : (VbaValue)o.Tank.Level, (o, a, v) =>
        {
            if (a.Has(0))
                o.Tank.Readings[(a[0], a[1])] = v;
            else
                o.Tank.Level = v;
        });
        t.Property("Readings() As Variant", o => o.All(), (o, v) => o.Take(v.AsArray!));
        t.Method("Fill(Amount As Double, [FromTop As Boolean = False]) As Boolean", async (o, a) => await o.Raise(a, o.Tank.Level + a[0]));
        t.Method("Drain", o => o.Tank.Level = 0);
        t.Method("Measure(ByRef Level As Double, ByRef Share)", (o, a) =>
        {
            a.Set(0, o.Tank.Level);
            a.Set(1, o.Tank.Level / o.Tank.Capacity);
        });
        t.Method("Pump(To As Tank, [Amount])", (o, a) =>
        {
            double amount = a.Has(1) ? a[1] : (VbaValue)o.Tank.Level;
            (o.Tank.Level, a.Object<TankObject>(0)!.Tank.Level) = (o.Tank.Level - amount, a.Object<TankObject>(0)!.Tank.Level + amount);
        });
        t.Method("Describe([Long As Boolean]) As String", (o, a) => a.Has(0) ? $"{o.Tank.Name} {(a[0] ? "long" : "short")}" : o.Tank.Name);
        t.Method("Count(ParamArray Things) As Long", (o, a) => a.Count);
        t.Method("Fail(Number As Long)", (o, a) => throw new VbaException(a[0], "It failed.", "Tank"));
        t.Method("Refuse", o => throw new InvalidOperationException("The tank does not want to."));
        t.Default("Item");
        t.Each(o => o.Tank.Readings.OrderBy(r => r.Key).Select(r => r.Value));
        t.Event("Overflow(ByVal Amount As Double, ByRef Cancel As Boolean)", "Before more is filled in than fits.");
        t.Event("Changed()");
        t.Unsupported("Paint([Color As XlRgbColor]) As Variant");
        t.Hide("Refuse");
    });

    public static VbaValue Of(Tank? tank) => tank == null ? VbaValue.Nothing : new TankObject(tank);

    /// <summary>A new level: the program is asked where it is too high.</summary>
    async ValueTask<VbaValue> Raise(VbaArguments a, double level)
    {
        if (level > tank.Capacity)
        {
            // What a procedure does to an argument given ByRef stands in the array afterwards.
            VbaValue[] given = [level - tank.Capacity, false];
            await a.Machine.RaiseAsync(this, "Overflow", given);
            if (given[1])
                return false;
            level = tank.Capacity;
        }
        tank.Level = level;
        await a.Machine.RaiseAsync(this, "Changed");
        return true;
    }

    VbaValue All()
    {
        var all = new VbaArray(VbaKind.Variant, (1, 2), (1, 2));
        foreach (var ((row, column), value) in tank.Readings)
        {
            if (row is 1 or 2 && column is 1 or 2)
                all[row, column] = value;
        }
        return all;
    }

    void Take(VbaArray values)
    {
        for (var i = values.Lower(); i <= values.Upper(); i++)
        {
            for (var j = values.Lower(1); j <= values.Upper(1); j++)
                tank.Readings[(i - values.Lower() + 1, j - values.Lower(1) + 1)] = values[i, j];
        }
    }

    public Tank Tank => tank;
    public override VbaType Type => Described;
    public override object Identity => tank;
}

sealed class ValveObject(Tank tank, int number) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<ValveObject>("Valve", t =>
    {
        t.Property("IsOpen As Boolean", o => o.Tank.Valves[o.Number - 1], (o, v) => o.Tank.Valves[o.Number - 1] = v);
        t.Get("Number As Long", o => o.Number);
        t.Method("Turn", o => o.Tank.Valves[o.Number - 1] ^= true);
        t.Default("IsOpen");
    });

    public Tank Tank => tank;
    public int Number => number is >= 1 and <= 3 ? number : throw new VbaException(9);
    public override VbaType Type => Described;
    public override object Identity => (tank, number);
}
