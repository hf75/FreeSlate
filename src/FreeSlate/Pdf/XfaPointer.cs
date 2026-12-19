using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    IReadOnlyList<PdfAnnotationArea> XfaAreas(XfaSheet sheet,int number)
    {
        if (!AccessRights.CanFillForms) return [];
        fieldList ??= ReadFields();
        var areas = new List<PdfAnnotationArea>();
        for (int i = 0; i < sheet.Boxes.Count; i++)
        {
            var box = sheet.Boxes[i];
            if (box.Instance is not { IsField:true } instance || instance.Private || instance.Omitted || instance.Locked) continue;
            var field = instance.Parent?.IsExclusive == true ? instance.Parent : instance;
            if (!xfaEditNames.TryGetValue(field.Path,out var name) ||
                bindings.GetValueOrDefault(name) is not { } link || !CanFill(link.Field) ||
                !XfaEditable(name) || !SignatureRestrictions.CanChangeField(name)) continue;
            double x = Math.Max(0,box.X), y = Math.Max(0,box.Y);
            double right = Math.Min(sheet.Width,box.X+box.W), bottom = Math.Min(sheet.Height,box.Y+box.H);
            if (x >= right || y >= bottom) continue;
            areas.Add(new(number,i,"Widget",x,y,right,bottom,[],false) { TabIndex = areas.Count });
        }
        return areas;
    }

    (string? Edit,string? Changed) ActivateXfa(PdfAnnotationRef key)
    {
        if (Page(key.Page).Xfa?.Boxes.ElementAtOrDefault(key.Index)?.Instance is not { } item) return default;
        var control = item.Parent?.IsExclusive == true ? item.Parent : item;
        if (!xfaEditNames.TryGetValue(control.Path,out var name) || !CanFillField(name)) return default;
        if (item.Kind != "checkButton") return (name,null);
        var field = Binding(name).Field;
        if (control.IsExclusive)
        {
            var on = Xfa.Child(item.Source,"items")?.Elements().FirstOrDefault()?.Value ?? "1";
            SetFieldValue(name,on);
        }
        else
        {
            var selected = fieldChanges.GetValueOrDefault(name)?.Indices ?? field.SelectedIndices;
            SetFieldSelection(name,selected.Count == 0 ? [0] : []);
        }
        return (null,name);
    }
}
