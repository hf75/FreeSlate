namespace FreeSlate.Vba;

/// <summary>A tab of a tab strip, or that of a page of a multipage, which has the same properties itself.</summary>
public sealed class VbaTab
{
    internal VbaTab(VbaControl strip) => Strip = strip;

    /// <summary>The tab strip or the multipage it is one of.</summary>
    public VbaControl Strip { get; }

    /// <summary>Its name in the collection of tabs; for a page a name nobody sees.</summary>
    public string Name { get; internal set; } = "";

    /// <summary>What it is labelled with.</summary>
    public string Caption { get; set; } = "";

    /// <summary>What is shown when the mouse rests on it.</summary>
    public string ControlTipText { get; set; } = "";

    /// <summary>A text of the program's own.</summary>
    public string Tag { get; set; } = "";

    /// <summary>The letter that selects it together with Alt; empty for none.</summary>
    public string Accelerator { get; set; } = "";

    public bool Visible { get; set; } = true;

    public bool Enabled { get; set; } = true;

    public override string ToString() => Name;
}
