using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>In which order the tab key goes through the boxes of a page.</summary>
public enum PdfTabOrder
{
    /// <summary>As the page lists them, which is the order in which they were added.</summary>
    AsListed,
    Rows, Columns,
    /// <summary>As the tags of the document have them.</summary>
    Tags
}

public sealed partial class PdfEditSession
{
    /// <summary>What carries out the scripts of fields that are filled in. At first these are the number formats, dates,
    /// limits and sums that forms are usually made of, without running a script.</summary>
    public IPdfFieldHandler FieldHandler { get; set; } = PdfFormulas.Standard;

    /// <summary>Put a box of a form on a page, with a field for it. If there is a field of the same kind and name, the box
    /// becomes another place for its value: what the field says stays then, and the box adds what it looks like.</summary>
    /// <returns>The box as the document has it now.</returns>
    public PdfFormControl AddField(int page,PdfFormControl control) => AddFields(page,control)[0];

    /// <summary>Put boxes of a form on a page in one step.</summary>
    /// <inheritdoc cref="AddField"/>
    public IReadOnlyList<PdfFormControl> AddFields(int page,params IReadOnlyList<PdfFormControl> controls)
    {
        Checked([page]);
        ArgumentNullException.ThrowIfNull(controls);
        if (controls.Count == 0) return [];
        var places = Form(controls.Count == 1 ? "Add field" : "Add fields",(pdf,plan) => pdf.BuildControls(plan,page,controls,CancellationToken));
        var stored = document.ReadControls(page,current:false).ToDictionary(c => c.Index);
        return places.Select(i => stored[i]).ToArray();
    }

    /// <summary>Change a box or its field: the place, the look, the value, the rules. Only that is written in which the
    /// given one differs from the one in the document. What a field says holds for all of its boxes. With the name of
    /// another field the box leaves the one it belongs to; a field with a single box is renamed.</summary>
    /// <param name="control">A box that was read or returned before, with other values:
    /// <c>session.ChangeField(box with { ReadOnly = true })</c>.</param>
    /// <returns>The box as the document has it now.</returns>
    public PdfFormControl ChangeField(PdfFormControl control)
    {
        ArgumentNullException.ThrowIfNull(control);
        _ = Form("Change field",(pdf,plan) => pdf.BuildControlChange(plan,control,CancellationToken));
        return document.ReadControls(control.Page,current:false).First(c => c.Index == control.Index);
    }

    /// <summary>Delete boxes of the form. A field goes with its last one.</summary>
    public void DeleteFields(params IReadOnlyList<PdfFormControl> controls)
    {
        ArgumentNullException.ThrowIfNull(controls);
        if (controls.Count == 0) return;
        Step(controls.Count == 1 ? "Delete field" : "Delete fields",(pdf,plan) => pdf.BuildControlDeletion(plan,controls,CancellationToken));
    }

    /// <summary>Delete fields, or groups of them, with all their boxes.</summary>
    public void DeleteFields(params IReadOnlyList<string> names)
    {
        ArgumentNullException.ThrowIfNull(names);
        if (names.Count == 0) return;
        Step(names.Count == 1 ? "Delete field" : "Delete fields",(pdf,plan) => pdf.BuildFieldDeletion(plan,names,CancellationToken));
    }

    /// <summary>Give a field another name, or a group of fields. Calculations, buttons and signatures that speak of it
    /// follow. There must be no field or group with the new name.</summary>
    public void RenameField(string name,string newName)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentException.ThrowIfNullOrEmpty(newName);
        Step("Rename field",(pdf,plan) => pdf.BuildFieldRenaming(plan,name,newName,CancellationToken));
    }

    /// <summary>Fill in a field as somebody does who uses the form: its rules hold, formats and sums follow. Buttons get
    /// the value they stand for, or "Off". A field that is read-only stays as it is and raises an exception, like a value
    /// that is not allowed.</summary>
    /// <param name="values">One value, none to empty the field, or several for a list that allows it.</param>
    public void FillField(string name,params IReadOnlyList<string> values)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(values);
        Step("Fill in field",(pdf,plan) => pdf.BuildFilling(plan,[(name,values.ToArray())],FieldHandler,CancellationToken));
    }

    /// <summary>Fill in several fields in one step, one after the other.</summary>
    /// <param name="values">The names of the fields with their values.</param>
    /// <inheritdoc cref="FillField"/>
    public void FillFields(IEnumerable<KeyValuePair<string,string>> values)
    {
        ArgumentNullException.ThrowIfNull(values);
        var all = values.Select(v => (v.Key,new[] { v.Value })).ToArray();
        if (all.Length != 0) Step("Fill in form",(pdf,plan) => pdf.BuildFilling(plan,all,FieldHandler,CancellationToken));
    }

    /// <summary>Give fields the values they have at first, all of them without a name.</summary>
    /// <param name="names">Names of fields or groups.</param>
    public void ResetFields(params IReadOnlyList<string> names)
    {
        ArgumentNullException.ThrowIfNull(names);
        Step("Reset form",(pdf,plan) => pdf.BuildReset(plan,names.Count == 0 ? null : names,FieldHandler,CancellationToken));
    }

    /// <summary>Make a step of the values that were entered in <see cref="Document"/> itself, by
    /// <see cref="PdfDocument.SetFieldValue"/> and the like. Without it the next step forgets them.</summary>
    public void CommitFieldValues() => Step("Fill in form",(pdf,plan) => pdf.BuildFieldValues(plan));

    /// <summary>Say in which order calculated fields get their values. Those that are not named follow in the order they
    /// had. A new calculated field is the last one.</summary>
    public void OrderCalculations(params IReadOnlyList<string> names)
    {
        ArgumentNullException.ThrowIfNull(names);
        Step("Order calculations",(pdf,plan) => pdf.BuildCalculationOrder(plan,names,CancellationToken));
    }

    /// <summary>Say how the tab key goes through the boxes of pages.</summary>
    /// <param name="pages">The numbers of the pages, all of them without one.</param>
    public void SetTabOrder(PdfTabOrder order,params IReadOnlyList<int> pages)
    {
        ArgumentNullException.ThrowIfNull(pages);
        if (!Enum.IsDefined(order)) throw new ArgumentOutOfRangeException(nameof(order));
        var wanted = pages.Count == 0 ? Enumerable.Range(1,PageCount).ToArray() : Checked(pages);
        Step("Set tab order",(pdf,plan) => pdf.BuildTabOrder(plan,wanted,order));
    }

    /// <summary>Let the tab key go through the boxes of a page in this order. The ones that are not named follow.</summary>
    /// <param name="controls">Boxes of one page.</param>
    public void SetTabOrder(params IReadOnlyList<PdfFormControl> controls)
    {
        ArgumentNullException.ThrowIfNull(controls);
        if (controls.Count != 0) Step("Set tab order",(pdf,plan) => pdf.BuildTabOrder(plan,controls));
    }

    // What the fields are and what they look like are two changes of the file, but one step.
    IReadOnlyList<int> Form(string name,Func<PdfDocument,ObjectPlan,PdfDocument.FormWork> change)
    {
        PdfDocument.FormWork? work = null;
        Together(name,() =>
        {
            Step(name,(pdf,plan) => work = change(pdf,plan));
            if (work!.Boxes.Count != 0 || work.Values.Count != 0) Step(name,(pdf,plan) => pdf.BuildFormLooks(plan,work,CancellationToken));
        });
        return work!.Places;
    }
}
