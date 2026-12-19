namespace FreeSlate;

/// <summary>Additional application capabilities from a verified usage-rights
/// signature. These decisions cannot override encryption or edit restrictions.
/// A signing-only save is distinct from permission to save other changes.</summary>
public sealed record PdfUsagePermission(bool RestrictToGrants, bool MaySave, bool MaySaveWhileSigning)
{
    internal static PdfUsagePermission From(PdfSignatureTransform rule, bool modern)
    {
        var grants = rule.UsageRights;
        bool save = grants.Contains("Document.FullSave") || !modern && rule.RestrictUsageChanges &&
            grants.Any(g => g is "Form.Add" or "Form.Delete" or "Form.FillIn" or "Form.Import" or
                "Form.SpawnTemplate" or "EF.Create" or "EF.Delete" or "EF.Modify" or "EF.Import");
        return new(rule.RestrictUsageChanges, save, save || grants.Contains("Signature.Modify"));
    }
}
