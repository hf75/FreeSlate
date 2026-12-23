using FreeSlate.Xlsx.Model;

namespace FreeSlate.Xlsx.Calc.Cubes;

/// <summary>What a cube answered to a question of a formula.</summary>
abstract class CubeAnswer
{
    /// <summary>The error a formula shows where the cube has no answer; null where it has one.</summary>
    public CellError? Error;

    /// <summary>Why the engine cannot tell: the formula keeps the value it has.</summary>
    public string? Unable;

    public bool IsKnown => Error == null && Unable == null;
}

/// <summary>A member of a cube, or a tuple of several.</summary>
sealed class CubeTuple : CubeAnswer
{
    /// <summary>The unique names of the members: [Products].[Color].&amp;[Red].</summary>
    public string[] Names = [];

    /// <summary>The unique names of their hierarchies.</summary>
    public string[] Hierarchies = [];

    /// <summary>What cells show for it: the caption of the last member (measured).</summary>
    public string Caption = "";
}

/// <summary>A set of a cube, as far as its tuples were asked for.</summary>
sealed class CubeSet(string text, int order, string[] by) : CubeAnswer
{
    public readonly string Text = text;

    /// <summary>How it is sorted, as CUBESET takes it; 0 for not at all.</summary>
    public readonly int Order = order;

    public readonly string[] By = by;

    /// <summary>The unique names of the hierarchies its members are of; none of a set without members.</summary>
    public string[] Hierarchies = [];

    /// <summary>Its first tuples.</summary>
    public CubeTuple[] First = [];

    /// <summary>Whether <see cref="First"/> has all of them.</summary>
    public bool IsWhole;
}

/// <summary>How many tuples a set has.</summary>
sealed class CubeCount : CubeAnswer
{
    public double Number;
}

/// <summary>The value at a place in a cube: that of a measure for some members and sets.</summary>
sealed class CubeCell(string[] names, string group, CubeSet[] sets) : CubeAnswer
{
    /// <summary>The unique names of the members, in the order of their hierarchies' names.</summary>
    public readonly string[] Names = names;

    /// <summary>What it has in common with those it can be asked for together with: the hierarchies and the sets.</summary>
    public readonly string Group = group;

    public readonly CubeSet[] Sets = sets;

    /// <summary>Whether it waits to be asked for.</summary>
    public bool Waits = true;

    /// <summary>The value; a blank where the cube has nothing there.</summary>
    public ModelValue Value;

    /// <summary>The format the measure has.</summary>
    public string Format = "";
}
