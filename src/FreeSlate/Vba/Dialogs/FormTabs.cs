namespace FreeSlate.Vba.Dialogs;

/// <summary>A tab of a tab strip, or that of a page of a multipage.</summary>
sealed class FormTab(FormTabs strip) : VbaObject
{
    internal static readonly VbaType Described = VbaType.Of<FormTab>("Tab", t =>
    {
        t.Property("Caption As String", o => o.Caption, (o, v) => o.Set(() => o.Caption = v));
        t.Property("ControlTipText As String", o => o.Tip, (o, v) => o.Tip = v);
        t.Property("Enabled As Boolean", o => o.IsUsable, (o, v) => o.Set(() => o.IsUsable = v));
        t.Property("Index As Long", o => o.strip.Items.IndexOf(o), (o, v) => o.strip.Move(o, v));
        t.Property("Name As String", o => o.Name, (o, v) => o.Name = v);
        t.Property("Tag As String", o => o.Tag, (o, v) => o.Tag = v);
        t.Property("Visible As Boolean", o => o.IsShown, (o, v) => o.Set(() => o.IsShown = v));
        t.Property("Accelerator As String", o => o.Accelerator, (o, v) => o.Set(() => o.Accelerator = FormControl.Letter(v)));
        t.Default("Caption");
    });

    internal readonly FormTabs strip = strip;
    string name = "", caption = "", tip = "", tag = "", accelerator = "";
    bool isVisible = true, isEnabled = true;
    FormControl? page;

    /// <summary>The page of the tab, which then has its name, its text and the rest; null for a tab strip.</summary>
    internal FormControl? Page
    {
        get => page;
        set
        {
            if (value != null)
            {
                // A page from the designer has a name of its own beside that of its tab, which nobody sees.
                (value.Name, value.Caption, value.Tip, value.Tag, value.Accelerator) = (value.Name.Length > 0 ? value.Name : Name, Caption, Tip, Tag, Accelerator);
                (value.IsVisible, value.IsEnabled) = (IsShown, IsUsable);
            }
            page = value;
        }
    }

    internal string Name
    {
        get => page?.Name ?? name;
        set => name = page != null ? page.Name = value : value;
    }

    internal string Caption
    {
        get => page?.Caption ?? caption;
        set => caption = page != null ? page.Caption = value : value;
    }

    internal string Tip
    {
        get => page?.Tip ?? tip;
        set => tip = page != null ? page.Tip = value : value;
    }

    internal string Tag
    {
        get => page?.Tag ?? tag;
        set => tag = page != null ? page.Tag = value : value;
    }

    internal string Accelerator
    {
        get => page?.Accelerator ?? accelerator;
        set => accelerator = page != null ? page.Accelerator = value : value;
    }

    internal bool IsShown
    {
        get => page?.IsVisible ?? isVisible;
        set => isVisible = page != null ? page.IsVisible = value : value;
    }

    internal bool IsUsable
    {
        get => page?.IsEnabled ?? isEnabled;
        set => isEnabled = page != null ? page.IsEnabled = value : value;
    }

    public override VbaType Type => Described;

    internal void Set(Action change)
    {
        change();
        strip.Owner.Show();
    }
}

/// <summary>The tabs of a tab strip or a multipage, and which of them is in front.</summary>
sealed class FormTabs(FormControl owner)
{
    internal readonly FormControl Owner = owner;
    internal readonly List<FormTab> Items = [];

    internal bool IsMultiRow;

    /// <summary>0 for tabs, 1 for buttons, 2 for none; and the side they are on: top, bottom, left, right.</summary>
    internal int Style, Orientation;

    /// <summary>The size of the tabs in hundredths of a millimeter; 0 where each is as large as its text.</summary>
    internal int FixedWidth, FixedHeight;

    /// <summary>The first tab that is shown where not all have room.</summary>
    internal int First;

    internal FormTab? Front { get; private set; }

    internal int Index => Front == null ? -1 : Items.IndexOf(Front);

    /// <summary>The page in front of a multipage.</summary>
    internal FormControl? FrontPage => Front?.Page;

    internal void Begin(VbaControl design, FormControl.Values from)
    {
        (IsMultiRow, Style, Orientation) = (from.Yes("MultiRow"), from.Number("Style"), from.Number("TabOrientation"));
        (FixedWidth, FixedHeight) = (FormControl.Measure(from.Points("TabFixedWidth")), FormControl.Measure(from.Points("TabFixedHeight")));
        Items.Clear();
        foreach (var tab in design.Tabs)
        {
            Items.Add(new FormTab(this)
            {
                Name = tab.Name, Caption = tab.Caption, Tip = tab.ControlTipText, Tag = tab.Tag, Accelerator = tab.Accelerator, IsShown = tab.Visible, IsUsable = tab.Enabled,
            });
        }
        Front = from.Number("Value", -1) is var front && front >= 0 && front < Items.Count ? Items[front] : null;
    }

    /// <summary>A program brings a tab to the front by its number; -1 for none, error 380 for one there is not.</summary>
    internal ValueTask SetAsync(int index) => index >= -1 && index < Items.Count ? GoAsync(index < 0 ? null : Items[index]) : throw FormErrors.Refused();

    /// <summary>Brings a tab to the front: Change, and the Layout of a multipage's page that comes to be seen (measured).</summary>
    internal async ValueTask GoAsync(FormTab? tab)
    {
        if (tab == Front)
            return;
        Front = tab;
        Owner.Show();
        if (tab?.Page != null && Owner.Dialog is { IsVisible: false } dialog)
            await dialog.EnterPageAsync(Owner);
        await Owner.RaiseAsync("Change");
        if (Front?.Page is { } page && Owner.Dialog is { IsVisible: true })
            await page.RaiseAsync("Layout");
    }

    /// <summary>The next tab the user can choose from the one in front, going round (measured with the arrow keys); null where there is no other.</summary>
    internal FormTab? Next(int step)
    {
        for (var i = 1; i < Items.Count; i++)
        {
            var tab = Items[((Index + step * i) % Items.Count + Items.Count) % Items.Count];
            if (tab is { IsShown: true, IsUsable: true })
                return tab;
        }
        return null;
    }

    internal FormTab Insert(string? name, string? caption, int index)
    {
        if (index < 0 || index > Items.Count)
            throw FormErrors.Raise(FormErrors.BadArgument);
        if (Owner.Dialog is { Design: not null } designer)
            return designer.DesignTab(this, name, caption, index);
        var kind = Owner.Kind == VbaControlKind.MultiPage ? "Page" : "Tab";
        name ??= Free(kind);
        var tab = new FormTab(this) { Name = name, Caption = caption ?? name };
        Items.Insert(index, tab);
        if (kind == "Page")
        {
            tab.Page = FormControl.FreshPage(tab, Owner);
            Owner.Controls.Insert(index, tab.Page);
        }
        Front ??= tab;
        Owner.Show();
        return tab;
    }

    /// <summary>Tabs.Add and Pages.Add: a name, a caption and a place may be given; without a caption the tab shows its name.</summary>
    internal FormTab Add(VbaArguments a)
    {
        var name = a.Has(0) ? a.Region.ToText(a[0]) : null;
        return Insert(name, a.Has(1) ? a.Region.ToText(a[1]) : null, a.Has(2) ? a.Region.ToLong(a[2]) : Items.Count);
    }

    /// <summary>A tab by its name or its number.</summary>
    internal FormTab At(VbaValue key, VbaRegion region) => Has(key, region) ?? throw FormErrors.Raise(FormErrors.BadArgument);

    internal FormTab? Has(VbaValue key, VbaRegion region)
    {
        if (key.AsObject is { } given)
            key = given is FormControl { Tab: { } own } ? own.Name : given.GetDefault();
        if (key.kind == VbaKind.String)
            return Items.Find(t => t.Name.Equals(key.Characters, StringComparison.OrdinalIgnoreCase));
        return region.ToLong(key) is var i && i >= 0 && i < Items.Count ? Items[i] : null;
    }

    /// <summary>The size of all tabs: less than 4 points means each its own, below nothing and beyond 32767 is refused (measured: 3 reads 0, -5 and 100000 raise 380).</summary>
    internal static int Fixed(double points) => points < 0 || points > 32767 ? throw FormErrors.Refused() : points < 4 ? 0 : FormControl.Measure(points);

    string Free(string kind)
    {
        for (var number = 1; ; number++)
        {
            var name = kind + number.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (!Items.Exists(t => t.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                return name;
        }
    }

    /// <summary>Takes a tab away; where it was in front, the one behind it is, else the last (as the engine's designer has it).</summary>
    internal async ValueTask RemoveAsync(FormTab tab)
    {
        var at = Items.IndexOf(tab);
        if (at < 0)
            return;
        if (Owner.Dialog is { Design: not null } designer)
            designer.UndesignTab(this, tab);
        Items.RemoveAt(at);
        if (tab.Page != null)
            Owner.Controls.Remove(tab.Page);
        if (Front == tab)
        {
            Front = null;
            await GoAsync(Items.Count == 0 ? null : Items[Math.Min(at, Items.Count - 1)]);
        }
        Owner.Show();
    }

    internal void Move(FormTab tab, int index)
    {
        if (index < 0 || index >= Items.Count)
            throw FormErrors.Refused();
        Items.Remove(tab);
        Items.Insert(index, tab);
        if (tab.Page != null)
            Owner.Controls.Sort((a, b) => Items.IndexOf(a.Tab!).CompareTo(Items.IndexOf(b.Tab!)));
        Owner.Show();
    }
}
