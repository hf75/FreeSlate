using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Local attributes for a Form element representing page content.
/// Role uses the PDF names rb, cb, pb, tv and (in PDF 2.0) lb. The state of
/// a check box or radio button is on, off or neutral.</summary>
public sealed record PdfPrintField(string? Role, string Description, string? Checked, string Owner, string? Namespace)
{
    public bool ReadOnly => true;
    public string Kind => Role switch
    {
        "rb" => "RadioButton", "cb" => "CheckBox", "pb" => "PushButton",
        "tv" => "Text", "lb" => "ListBox", _ => "Unspecified"
    };
}

/// <summary>UTF-16 range and value in an accessible page. This is printed
/// page content. It has no widget, action, field name or editable state.</summary>
public sealed record PdfAccessiblePrintField(int? ObjectNumber, PdfPrintField Field, string Name, string Value,
    int Start, int Length);

public sealed partial record PdfStructureElement
{
    /// <summary>Non-inheritable print field attributes on a standard Form element.</summary>
    public PdfPrintField? PrintField { get; init; }
}

public sealed partial class PdfDocument
{
    /// <summary>One-based pages containing non-interactive fields in the
    /// logical structure. Values are available via AccessibilityContent.</summary>
    public IReadOnlyList<int> PrintFieldPages
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            if (!AccessRights.CanExtractForAccessibility)
                throw new UnauthorizedAccessException("PDF permissions prohibit assistive extraction.");
            return Tagged.PrintFields.Order().ToArray();
        }
    }

    sealed partial class StructureReader
    {
        // ISO 32000-1 Table 348 and ISO 32000-2 Table 383. An owner
        // defines a separate attribute set. Never merge across owners,
        // namespaces or the parent chain.
        bool PrintOwner(string owner) => owner == "PrintField" ||
            file.Version == "2.0" && owner is not ("Layout" or "List" or "Table" or "Artifact");

        bool PrintRole(string role) => role is "rb" or "cb" or "pb" or "tv" || role == "lb" && file.Version == "2.0";

        void CheckPrintAttributes(bool form, string owner, Dict attribute)
        {
            if (owner != "PrintField" && !form) return;
            object? Get(string key) => file.Resolve(attribute.Get(key));
            bool defined = owner == "PrintField" || Get("Role") != null || Get("Checked") != null ||
                Get("checked") != null || Get("Desc") != null;
            if (!defined) return;
            void Problem(string key,string message) => Error("structure.printField."+key,message,"14.8.5.6");
            if (!form)
            {
                if (file.Version == "2.0") Problem("element","A non-interactive field belongs to a Form structure element.");
                return;
            }
            if (!PrintOwner(owner))
            {
                Problem("owner","This standard attribute owner cannot define a print field.");
                return;
            }
            if (Get("Role") is { } kind && (kind is not string role || !PrintRole(role)))
                Problem("role","Invalid print field Role for the effective PDF edition.");
            if (Get("checked") is not (null or "on" or "off" or "neutral") ||
                file.Version == "2.0" && Get("Checked") is not (null or "on" or "off" or "neutral"))
                Problem("state","The state of a check box or radio button must be on, off or neutral.");
            if (Get("Desc") is { } description)
            {
                if (description is byte[] bytes) file.CheckedText(bytes,owner:diagnosticObject);
                else Problem("description","The alternate field name must be a text string.");
            }
        }

        PdfPrintField? PrintField(IReadOnlyList<PdfStructureAttribute> attributes, bool explicitOwner)
        {
            var choice = attributes.FirstOrDefault(a => a.Owner == "PrintField") ??
                attributes.FirstOrDefault(a => PrintOwner(a.Owner) && a.Name == "Role" && a.NameValue && a.Value is string v && PrintRole(v));
            if (choice == null) return explicitOwner ? new(null,"",null,"PrintField",null) : null;
            string? Get(string key) => attributes.FirstOrDefault(a => a.Owner == choice.Owner &&
                a.Namespace == choice.Namespace && a.Name == key && a.NameValue == (key != "Desc"))?.Value as string;
            string? role = Get("Role") is { } value && PrintRole(value) ? value : null;
            string? state = null;
            if (role is "rb" or "cb")
            {
                string? provided = (file.Version == "2.0" ? Get("Checked") : null) ?? Get("checked");
                state = provided is "on" or "neutral" ? provided : "off";
            }
            return new(role,Get("Desc") ?? "",state,choice.Owner,choice.Namespace);
        }
    }
}
