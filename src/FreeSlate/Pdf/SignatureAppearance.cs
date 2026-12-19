using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A named, plain-text appearance supplied by the signing application.
/// The label is a human-readable claim. No trust indicator is generated from
/// signature verification, and the label never participates in that decision.</summary>
public sealed record PdfSignatureAppearance(string Name, string Label);

public sealed partial class PdfDocument
{
    // ISO 32000-1 12.7.4.5 and ISO 32000-2 12.7.5.5. Only paint a widget
    // associated with one identifiable page. Do not copy a prior rollover,
    // a field's JavaScript or a document-supplied appearance into the label.
    void PrepareSignatureAppearance(ObjectPlan plan, FieldBinding binding, PdfSignatureRequest request,
        CancellationToken token)
    {
        var selection = request.Appearance;
        if (selection != null && (string.IsNullOrWhiteSpace(selection.Name) || selection.Name.Length > 4096 ||
            string.IsNullOrWhiteSpace(selection.Label) || selection.Label.Length > 2048 ||
            selection.Name.Any(char.IsControl) || selection.Label.Any(char.IsControl)))
            throw new ArgumentException("Expected a named, single-line signature appearance.", nameof(request));

        int visible = 0;
        var locations = new Dictionary<Dict,int>();
        foreach (var widget in binding.Widgets)
        {
            token.ThrowIfCancellationRequested();
            if (file.Name(widget.Get("Subtype")) != "Widget") continue;
            if (!locations.TryAdd(widget,0) || locations.Count > 100_000)
                throw new InvalidDataException("Repeated or excessive signature widgets.");
        }
        if (Version == "2.0" && locations.Count > 1)
            throw new InvalidDataException("A PDF 2.0 signature field can have only one widget.");

        if (locations.Count != 0)
        {
            // Legacy fields can have distinct widgets on the same or different
            // pages. Require an unambiguous owner for each painted appearance.
            int visits = 2_000_000;
            for (int p = 0; p < pages.Count; p++)
                foreach (var item in file.Array(pages[p].Page.Get("Annots")))
                {
                    if ((visits & 255) == 0) token.ThrowIfCancellationRequested();
                    if (--visits < 0) throw new InvalidDataException("Excessive page annotations.");
                    if (file.Dictionary(item) is not { } widget || !locations.TryGetValue(widget,out int prior)) continue;
                    if (prior != 0) throw new InvalidDataException("Shared signature widget.");
                    locations[widget] = p+1;
                }
        }
        string label = selection?.Label ?? "Signature";
        int budget = 8_000_000;
        foreach (var (widget,number) in locations)
        {
            token.ThrowIfCancellationRequested();
            if (file.Rectangle(widget.Get("Rect")) is not [var x, var y, var right, var top] ||
                (x == right) != (y == top))
                throw new InvalidDataException("A signature widget must be visible or have zero width and height.");
            if (x == right || ((int)file.Num(widget.Get("F")) & (2|32)) != 0) continue;
            if (widget.Number == null || number == 0 ||
                file.Dictionary(widget.Get("P")) is { } owner && owner != pages[number-1].Page)
                throw new InvalidDataException("The visible signature must identify an indirect widget and page.");
            if ((budget -= label.Length + 512) < 0) throw new InvalidDataException("Excessive signature appearances.");
            visible++;
            var page = Page(number);
            // Use the ordinary Unicode-capable appearance writer with fresh
            // resources. A stored name or appearance cannot select fonts or
            // colour for a label owned by the signing application.
            var control = new Dict
            {
                ["Rect"] = widget.Get("Rect"), ["Q"] = 1.0,
                ["DA"] = "/Helv 0 Tf 0 g"u8.ToArray(),
                ["MK"] = new Dict { ["BG"] = new object[] { 1.0 },
                    ["R"] = file.Num(file.Dictionary(widget.Get("MK"))?.Get("R")) },
                WidgetEdit = new([label], [], null, null, false, null)
            };
            var form = new Dict { ["DR"] = new Dict() };
            var field = binding.Field with { Type = "Tx", Flags = 0 };
            var graphics = new Interpreter(file, fonts, hidden, page, _ => null);
            if (!graphics.FitsField(control,form,0,label,null,right-x,top-y))
                throw new InvalidDataException("The signature label does not fit its widget.");
            var normal = graphics.SaveAppearance(plan,control,form,field);
            var change = plan.Patch(widget);
            change["AP"] = new Dict { ["N"] = normal };
            change["AS"] = null;
        }
        if (selection != null && visible == 0)
            throw new InvalidOperationException("The requested signature appearance requires a visible widget.");
    }
}
