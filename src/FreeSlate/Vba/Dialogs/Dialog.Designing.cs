using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

// A dialog as it is designed: what a macro that writes macros works with (VBComponent.Designer). Its controls are those of dialogs that run, so that they have the same members, but nothing is
// raised, the window is never shown, and what changes is taken over into the design before anybody reads that.
sealed partial class Dialog
{
    /// <summary>The design this one changes; null for a dialog that runs.</summary>
    internal VbaForm? Design { get; }

    /// <summary>What each control had when it was read or taken over last: only what a program changed since then goes into the design.</summary>
    readonly Dictionary<FormControl, Dictionary<string, object?>> known = [];

    bool isTaking;

    Dialog(DialogStack all, VbaForm design)
    {
        (this.all, Design) = (all, design);
        Root = new FormControl(this, VbaControlKind.Form, FormsLibrary.UserForm);
        Root.Begin(design);
        (StartUpPosition, ShowsModal) = ((int)design["StartUpPosition"]!, design["ShowModal"] is not false);
        (IsRightToLeft, HasHelpButton, HasHelp) = (design["RightToLeft"] is true, design["WhatsThisButton"] is true, design["WhatsThisHelp"] is true);
        (Left, Top) = (design.Left - 3.75, design.Top - 1.5);
        Window = new FormWindow(this);
        IsLoaded = true;
        foreach (var control in Root.All.Append(Root).ToList())
            Enter(control);
    }

    /// <summary>The designer of a dialog: there is one as long as the project has the dialog.</summary>
    internal static Dialog Designer(DialogStack all, VbaForm design) => design.Open ??= new Dialog(all, design);

    void Enter(FormControl control)
    {
        (control.IsMade, control.IsDesigned, control.IsChanged) = (true, true, false);
        known[control] = control.Designed!.PropertyNames.ToDictionary(name => name, name => Plain(control, name));
    }

    /// <summary>What a property of a control is worth now, as the design has its values.</summary>
    static object? Plain(FormControl control, string name)
    {
        if (name == "Font")
        {
            var font = control.Font;
            return new VbaControlFont(font.Name, font.Size) { Weight = font.Weight, Italic = font.IsItalic, Underline = font.IsUnderlined, Strikethrough = font.IsStruckThrough, Charset = font.Charset };
        }
        if (control.Type.Find(name) is not { get: not null, Parameters.Count: 0 })
            return null;
        VbaValue value;
        try
        {
            value = control.Call(name);
        }
        catch (VbaException)
        {
            // Nothing that can be told now: the row of a list that has none.
            return null;
        }
        return value.Kind switch
        {
            VbaKind.Empty or VbaKind.Null => null,
            VbaKind.Boolean => value.ToBoolean(),
            VbaKind.String => value.ToText(),
            VbaKind.Object => value.AsObject as VbaPicture,
            VbaKind.Single or VbaKind.Double or VbaKind.Currency => Math.Round(value.ToDouble(), 4),
            _ => value.ToInt32(),
        };
    }

    /// <summary>Takes over into the design what programs changed.</summary>
    internal void TakeOver()
    {
        if (isTaking || Design == null)
            return;
        isTaking = true;
        try
        {
            foreach (var control in Root.All.Append(Root).ToList())
            {
                if (control.Designed is not { } design || !known.TryGetValue(control, out var before))
                    continue;
                foreach (var name in design.PropertyNames)
                {
                    if (name is "Name" or "TabIndex" || Plain(control, name) is var now && Equals(now, before[name]))
                        continue;
                    before[name] = now;
                    // The design has the place of the inside of the window.
                    if (control == Root && now is double place && name is "Left" or "Top")
                        now = (double)now! + (name == "Left" ? 3.75 : 1.5);
                    try
                    {
                        design[name] = now is VbaPicture picture ? picture.Kind == 0 ? null : picture.Data.ToArray() : now;
                    }
                    catch (InvalidOperationException)
                    {
                        // A value a control can have while it runs and no design can keep.
                    }
                }
                foreach (var inner in control.Controls)
                {
                    if (inner.Designed?.Site is { } site)
                        site["TabIndex"] = (long)Math.Max(0, inner.TabIndex);
                }
                if (design.Controls.Count == control.Controls.Count)
                {
                    for (var i = 0; i < control.Controls.Count; i++)
                    {
                        if (control.Controls[i].Designed is { } inner && design.Controls[i] != inner)
                            design.Move(inner, i);
                    }
                }
                if (control is { Kind: VbaControlKind.TabStrip, Tabs: { } strip } && strip.Items.Count == design.Tabs.Count)
                {
                    foreach (var (tab, to) in strip.Items.Zip(design.Tabs))
                    {
                        (to.Name, to.Caption, to.ControlTipText, to.Tag, to.Accelerator) = (tab.Name, tab.Caption, tab.Tip, tab.Tag, tab.Accelerator);
                        (to.Visible, to.Enabled) = (tab.IsShown, tab.IsUsable);
                    }
                }
            }
        }
        finally
        {
            isTaking = false;
        }
    }

    /// <summary>A property of the dialog itself was set in the design (VBComponent.Properties): the designer shows it too.</summary>
    internal void Told(string name)
    {
        try
        {
            switch (name)
            {
                case "InsideWidth" or "InsideHeight":
                    (Root.Width, Root.Height) = Design!.Extent;
                    break;
                case "Left" or "Top":
                    (Left, Top) = (Design!.Left - 3.75, Design.Top - 1.5);
                    break;
                case "Font":
                    break;
                default:
                    if (Root.Type.Find(name) is { let: not null })
                        Root.Let(name, Design![name] switch { bool yes => yes, int number => number, double number => number, string text => text, byte[] file => new VbaPicture(file), _ => VbaValue.Nothing });
                    break;
            }
        }
        catch (VbaException)
        {
            // What a running dialog may not change.
        }
        known[Root][name] = Plain(Root, name);
    }

    // ---------------------------------------------------------------- controls that come and go

    /// <summary>A new control, as the designer makes one.</summary>
    internal FormControl DesignControl(FormControl holder, VbaControlKind kind, string? name)
    {
        TakeOver();
        var control = holder.Take(holder.Designed!.Add(kind, name));
        foreach (var made in control.All.Append(control).ToList())
            Enter(made);
        return control;
    }

    internal void Undesign(FormControl control)
    {
        if (control.Holder is not { } holder)
            return;
        TakeOver();
        holder.Designed!.Remove(control.Designed!);
        holder.Take(control);
    }

    internal FormTab DesignTab(FormTabs strip, string? name, string? caption, int index)
    {
        TakeOver();
        var design = strip.Owner.Designed!;
        if (design.Kind == VbaControlKind.MultiPage)
        {
            var page = design.Add(VbaControlKind.Page, name);
            if (caption != null)
                page.Caption = caption;
            design.Move(page, index);
            var tab = new FormTab(strip) { Name = page.Name, Caption = page.Caption };
            strip.Items.Insert(index, tab);
            Enter(strip.Owner.Take(page, tab, index));
            return tab;
        }
        var added = design.AddTab(caption);
        if (name != null)
            (added.Name, added.Caption) = (name, caption ?? name);
        var made = new FormTab(strip) { Name = added.Name, Caption = added.Caption };
        strip.Items.Add(made);
        strip.Move(made, index);
        return made;
    }

    internal void UndesignTab(FormTabs strip, FormTab tab)
    {
        TakeOver();
        var design = strip.Owner.Designed!;
        if (tab.Page != null)
            design.Remove(tab.Page.Designed!);
        else
            design.RemoveTab(design.Tabs[strip.Items.IndexOf(tab)]);
    }

    /// <summary>What only the designer may change of a dialog's window; an error for one that runs.</summary>
    internal void Decide(string name, VbaValue value, int error) => (Design ?? throw VbaErrors.Raise(error))[name] = value.ToBoolean();
}
