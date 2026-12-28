using FreeSlate.Pdf;

namespace FreeSlate;

// The second of the two steps that change a form. The boxes and fields are there now, and are filled in and drawn like
// those of any other form.
public sealed partial class PdfDocument
{
    internal void BuildFormLooks(ObjectPlan plan,FormWork work,CancellationToken token)
    {
        _ = DisplayFields;
        var before = CaptureFields();
        try
        {
            // What somebody has typed into this document and not saved is not part of this step.
            fieldChanges.Clear();
            widgetOverrides.Clear();
            defaulted.Clear();
            authoring = true;
            Dict Widget((int Page,int Index) place) => file.Dictionary(file.Array(Page(place.Page).Page.Get("Annots"))[place.Index]) ?? throw new InvalidDataException("Missing PDF widget.");
            var boxes = work.Boxes.Select(b => (Widget:Widget(b),b.Page)).ToArray();
            afresh = new HashSet<Dict>(boxes.Select(b => b.Widget),ReferenceEqualityComparer.Instance);
            foreach (var (name,values,on) in work.Values)
            {
                token.ThrowIfCancellationRequested();
                var chosen = on is { } place ? new[] { Array.IndexOf(Binding(name).Widgets,Widget(place)) } : null;
                if (chosen is [< 0]) throw new InvalidDataException("Missing PDF widget.");
                if (!ChangeForm(name,chosen == null ? values : [Binding(name).Field.ExportValues[chosen[0]]],chosen,PdfFormulas.Standard,false).Accepted)
                    throw new ArgumentException("The scripts of the field "+name+" do not accept its value.");
            }
            foreach (string name in work.Values.Select(v => v.Name).Concat(boxes.Select(b => file.QualifiedFieldName(b.Widget))).Distinct())
                if (bindings.GetValueOrDefault(name) is { Field:{ Type:"Btn" } field } && (field.Flags & (AnnotationWriter.Radio|AnnotationWriter.Mandatory)) == (AnnotationWriter.Radio|AnnotationWriter.Mandatory) &&
                    (fieldChanges.GetValueOrDefault(name)?.Indices.Length ?? field.SelectedIndices.Count) == 0)
                    throw new ArgumentException("One of the buttons of "+name+" has to be selected from the start.");
            if (fieldChanges.Count != 0) BuildFormChanges(plan);
            var acro = file.Dictionary(file.Catalog.Get("AcroForm")) ?? new();
            foreach (var (widget,page) in boxes)
            {
                token.ThrowIfCancellationRequested();
                if (!widgetOverrides.ContainsKey(widget)) Redraw(plan,acro,widget,page);
            }
        }
        finally
        {
            (authoring,afresh) = (false,null);
            RestoreFields(before);
        }
    }

    // Draw a box for the value it has.
    void Redraw(ObjectPlan plan,Dict acro,Dict widget,int page)
    {
        // Table 166. A box without an extent is not seen.
        if (file.Rectangle(widget.Get("Rect")) is not [var x,var y,var x2,var y2] || x2 <= x || y2 <= y)
        {
            if (widget.Get("AP") != null && file.Name(file.FieldAttribute(widget,"FT")) != "Btn") plan.Patch(widget)["AP"] = null;
            return;
        }
        string name = file.QualifiedFieldName(widget);
        var binding = bindings.GetValueOrDefault(name);
        int at = binding == null ? -1 : Array.IndexOf(binding.Widgets,widget);
        var control = ReadControl(widget,new(0,0,1,1),current:false);
        var field = at >= 0 ? binding!.Field : new PdfFormField(name,file.Name(file.FieldAttribute(widget,"FT")),(int)file.Num(file.FieldAttribute(widget,"Ff")),[],[],[],"");
        if (control is PdfOtherControl) return;
        if (control is PdfCheckBox or PdfRadioButton)
        {
            string state = at >= 0 ? binding!.OnStates[at%binding.OnStates.Length] :
                file.Dictionary(file.Dictionary(widget.Get("AP"))?.Get("N")) is { Stream:null } looks ? looks.Keys.FirstOrDefault(k => k != "Off") ?? "Yes" : "Yes";
            var shown = Copied();
            shown["AS"] = file.Name(widget.Get("AS"),at >= 0 && binding!.Field.SelectedIndices.Contains(at) ? state : "Off");
            SaveLook(plan,acro,field,widget,shown,page,state,anew:true);
            return;
        }
        var own = widget;
        if (control is PdfTextField { Password:false } or PdfComboBox or PdfListBox)
        {
            string[] values = at >= 0 ? field.Values.ToArray() : control switch
            {
                PdfTextField text => text.Value.Length == 0 ? [] : [text.Value], PdfComboBox combo => combo.Value.Length == 0 ? [] : [combo.Value], PdfListBox list => list.Values.ToArray(), _ => []
            };
            var (formatted,color) = Formatted(binding?.ActionOwners.FirstOrDefault() ?? Owner(widget),name,values);
            own = Copied();
            own.WidgetEdit = new(values,at >= 0 ? field.SelectedIndices.ToArray() : new ChoiceItems([],[]).Match([],[]),formatted,null,false,color);
        }
        SaveLook(plan,acro,field,widget,own,page,null,anew:true);

        Dict Copied()
        {
            var copy = new Dict { WidgetOwner = file.FieldParent(widget) };
            foreach (var (key,value) in widget) copy[key] = value;
            return copy;
        }
    }

    // What the format of a field makes of its value. A script that this library does not know makes nothing of it.
    (string? Text,uint? Color) Formatted(Dict owner,string name,string[] values)
    {
        if (Scripts(owner).Format is not { Length:>0 } script) return default;
        var reply = PdfFormulas.Standard.Handle(new(new PdfFieldTrigger(name,"F",name,true,null),script,values,_ => []));
        return reply is { Handled:true,Accepted:true,Values:[var text] } ? (text,reply.TextColor) : default;
    }

    // ---- Values that are entered in a form as anybody enters them who fills it in ----

    /// <summary>Enter values and save them as a part of the next state of the document.</summary>
    internal void BuildFilling(ObjectPlan plan,IReadOnlyList<(string Name,string[] Values)> values,IPdfFieldHandler handler,CancellationToken token)
    {
        var before = CaptureFields();
        try
        {
            foreach (var (name,data) in values)
            {
                token.ThrowIfCancellationRequested();
                if (!EditField(name,data,handler).Accepted) throw new ArgumentException("The field "+name+" does not accept this value.",nameof(values));
            }
            BuildFieldValues(plan);
        }
        catch
        {
            RestoreFields(before);
            throw;
        }
    }

    /// <summary>12.7.6.3. Give fields the values they have when the form is reset, all of them without a list.</summary>
    internal void BuildReset(ObjectPlan plan,IReadOnlyList<string>? names,IPdfFieldHandler handler,CancellationToken token)
    {
        var before = CaptureFields();
        try
        {
            var fields = DisplayFields.Where(f => f.Type is "Tx" or "Ch" || f.Type == "Btn" && (f.Flags & AnnotationWriter.Push) == 0).ToArray();
            string[] wanted = names == null ? fields.Select(f => f.Name).ToArray() :
                names.SelectMany(n => fields.Where(f => f.Name == n || f.Name.StartsWith(n+".",StringComparison.Ordinal)).Select(f => f.Name) is var found && found.Any() ? found :
                    throw new ArgumentException("The form has no field or group with the name "+n+".",nameof(names))).ToArray();
            wanted = wanted.Distinct().Where(n => bindings.GetValueOrDefault(n) != null && !IsPassword(Binding(n).Field)).ToArray();
            int remaining = 8_388_608;
            authoring = true;
            foreach (string name in wanted)
            {
                token.ThrowIfCancellationRequested();
                ApplyDefault(name,ref remaining);
            }
            // Calculated values follow the others.
            if (wanted.Length != 0) ChangeForm(wanted[0],[],null,handler,false,wanted);
            BuildFieldValues(plan);
        }
        catch
        {
            RestoreFields(before);
            throw;
        }
        finally { authoring = false; }
    }

    /// <summary>What has been entered in this document since it was opened, as a part of its next state.</summary>
    internal void BuildFieldValues(ObjectPlan plan)
    {
        if (!AccessRights.CanFillForms) throw new UnauthorizedAccessException("PDF permissions prohibit form filling.");
        _ = DisplayFields;
        if (!fieldChanges.Any(p => !IsPassword(Binding(p.Key).Field))) return;
        if (HasXfa && xfaMerge != null) CheckXfaSave();
        BuildFormChanges(plan);
        if (HasXfa) BuildXfaChanges(plan);
    }
}
