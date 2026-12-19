using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    static bool CompatibleXfaField(XfaInstance item,PdfFormField field)
    {
        string type = item.Kind switch
        {
            "checkButton" or "exclGroup" or "button" => "Btn","choiceList" => "Ch","signature" => "Sig",
            "imageEdit" => field.Type,_ => "Tx"
        };
        return field.Type == type && (item.Kind != "passwordEdit" || IsPassword(field));
    }

    static bool SameXfaFieldValue(XfaInstance item,FieldBinding linked)
    {
        var field = linked.Field;
        if (item.Private || IsPassword(field) || item.Kind is "imageEdit" or "button" or "signature" ||
            item.Initial == null && !item.IsExclusive) return true;
        var wanted = XfaStored(item);
        var actual = linked.RawValue == null ? Array.Empty<string>() : field.Values;
        if (actual.SequenceEqual(wanted)) return true;
        if (field.Type == "Ch" && item.Multi && actual.Order(StringComparer.Ordinal).SequenceEqual(wanted.Order(StringComparer.Ordinal)))
            return true;
        return actual.Count == 0 && (wanted.Length == 0 || wanted.Length == 1 &&
            (wanted[0] == "" || field.Type == "Btn" && wanted[0] == "Off"));
    }

    static bool HasXfaActions(XfaInstance item) => item.HasActions || item.IsExclusive && item.Children.Any(c => c.HasActions);
    bool XfaWidgetConflict(Dict widget) => file.Name(widget.Get("Subtype")) == "Widget" &&
        (file.Resolve(widget.Get("A")) != null || file.Resolve(widget.Get("AA")) != null);

    // Check the state that would actually be persisted. An explicit edit can
    // repair a stale counterpart, but an unrelated edit must not perpetuate it.
    void CheckXfaSave()
    {
        int visits = 1_000_000;
        foreach (var item in xfaMerge!.Fields)
        {
            if (item.Unresolved || xfaMerge.Find(item.Path) != item)
                throw new InvalidDataException("Unresolved XFA form mapping.");
            if (!xfaFields.TryGetValue(item,out var field)) continue;
            if (field == null || bindings.GetValueOrDefault(field.Field.Name) is not { } link)
                throw new InvalidDataException("Ambiguous XFA form mapping.");
            if (xfaSynthetic.Contains(link.Owner)) continue;
            if (!CompatibleXfaField(item,link.Field)) throw new InvalidDataException("Incompatible XFA field type.");
            if (!xfaCurrent.ContainsKey(item) && !SameXfaFieldValue(item,link))
                throw new InvalidDataException("Inconsistent XFA field value.");
            if (!HasXfaActions(item)) continue;
            foreach (var widget in link.Widgets)
            {
                if (--visits < 0) throw new InvalidDataException("XFA widget validation limit.");
                if (XfaWidgetConflict(widget)) throw new InvalidDataException("Conflicting XFA and PDF widget actions.");
            }
        }
    }

    // ISO 32000-1 12.7.8 and ISO 32000-2 Annex K. Compare the actual PDF
    // values, before any XFA fallback. No names, values or scripts in reports.
    void CheckXfaBindings(PdfDiagnostics report,CancellationToken token)
    {
        string clause = Version == "2.0" ? "K.2" : "12.7.8";
        var form = file.Dictionary(file.Catalog.Get("AcroForm"));
        int? owner = form?.Number ?? file.Catalog.Number;
        _ = DisplayFields;
        _ = Dataset;
        if (xfaMerge == null) return;
        int budget = 1_000_000;
        bool unresolved = false;
        foreach (var item in xfaMerge.Fields)
        {
            token.ThrowIfCancellationRequested();
            if (item.Unresolved || xfaMerge.Find(item.Path) != item)
            {
                unresolved = true;
                continue;
            }
            if (!xfaFields.TryGetValue(item,out var binding) || binding != null && xfaSynthetic.Contains(binding.Owner))
            {
                file.ContentViolation(clause,"xfa.missingField","An XFA field lacks a matching PDF field.",owner);
                continue;
            }
            if (binding == null || bindings.GetValueOrDefault(binding.Field.Name) is not { } linked)
            {
                unresolved = true;
                continue;
            }
            var field = linked.Field;
            int? number = linked.Owner.Number;
            if (!CompatibleXfaField(item,field))
                file.ContentViolation(clause,"xfa.fieldType","The PDF control differs from its XFA counterpart.",number);
            if (!SameXfaFieldValue(item,linked))
                file.ContentViolation(clause,"xfa.fieldValue","The XFA and PDF field values disagree.",number);
            if (!HasXfaActions(item)) continue;
            foreach (var widget in linked.Widgets)
            {
                if (--budget < 0) throw new NotSupportedException("XFA widget validation limit.");
                if (XfaWidgetConflict(widget))
                    file.ContentViolation(clause,"xfa.widgetAction","An XFA action and a PDF widget action target the same field.",widget.Number);
            }
        }
        if (unresolved)
            report.Add(clause,"xfa.dynamicBinding","An ambiguous or script-dependent XFA binding cannot be checked.","Limitation");
    }
}
