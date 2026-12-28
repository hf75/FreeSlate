using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Odf;

/// <summary>Writes the documents of Office as OpenDocument: the counterpart of <see cref="OdfReader"/>.</summary>
static class OdfWriter
{
    /// <summary>How deep documents within documents are followed.</summary>
    const int Deepest = 4;

    /// <summary>What kind of file of OpenDocument an ending says: which document, whether a template, whether one XML file; null for an ending of others.</summary>
    /// <param name="ending">The ending with its point.</param>
    public static (OdfKind Kind, bool Template, bool Flat)? Of(string ending) => ending.ToLowerInvariant() switch
    {
        ".odt" => (OdfKind.Text, false, false), ".ott" => (OdfKind.Text, true, false), ".fodt" => (OdfKind.Text, false, true),
        ".odm" => (OdfKind.Master, false, false), ".oth" => (OdfKind.Web, false, false),
        ".ods" => (OdfKind.Spreadsheet, false, false), ".ots" => (OdfKind.Spreadsheet, true, false), ".fods" => (OdfKind.Spreadsheet, false, true),
        ".odp" => (OdfKind.Presentation, false, false), ".otp" => (OdfKind.Presentation, true, false), ".fodp" => (OdfKind.Presentation, false, true),
        ".odg" => (OdfKind.Drawing, false, false), ".otg" => (OdfKind.Drawing, true, false), ".fodg" => (OdfKind.Drawing, false, true),
        ".odc" => (OdfKind.Chart, false, false), ".otc" => (OdfKind.Chart, true, false),
        ".odi" => (OdfKind.Image, false, false), ".oti" => (OdfKind.Image, true, false), ".odf" => (OdfKind.Formula, false, false),
        ".odb" => (OdfKind.Database, false, false),
        _ => null,
    };

    /// <summary>A file of Office, one that lies within another, as a package of OpenDocument; null for one there is no translation of.</summary>
    /// <param name="depth">How many documents it lies within.</param>
    public static byte[]? Translate(byte[] bytes, int depth)
    {
        if (depth > Deepest || OleContent.KindOf(bytes) is not { } kind)
            return null;
        if (kind.Main.Contains("spreadsheetml", StringComparison.Ordinal))
            return Workbook.Open(bytes).ToArray(WorkbookFormat.OpenDocument);
        if (kind.Main.Contains("presentationml", StringComparison.Ordinal))
            return OdpWriter.Write(new Pptx.PresentationContext(OpcPackage.Open(bytes)), drawing: false, template: false, password: null, depth);
        if (kind.Main.Contains("wordprocessingml", StringComparison.Ordinal))
        {
            using var text = new Docx.DocumentContext(OpcPackage.Open(bytes));
            return OdtWriter.Write(text, OdfKind.Text, template: false, password: null, depth);
        }
        return null;
    }
}
