using System.Xml;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Stored page metadata available before reading an XFA program or
/// replacing existing artwork. A rendering grant does not grant script access.</summary>
public sealed record PdfXfaRenderingNotice(int StoredPages, bool HasContent, bool HasAnnotations, string PdfVersion);

public enum PdfXfaRenderingStatus
{
    NotRequested, InvalidFlag, MissingForm, Restricted, Declined, ScriptDeclined, InvalidLayout, Rendered
}

public sealed record PdfXfaScriptNotice(string Path, int Instance, string Activity, string ContentType, string RunAt);
public sealed record PdfXfaScriptRequest(PdfXfaScriptNotice Action, string Script, string? RawValue, string Presence);
public sealed record PdfXfaScriptResult(string? Value = null, string? Presence = null, bool? Decision = null);

/// <summary>Optional local interpreter for opening events. Authorization
/// precedes delivery of the program and the current occurrence's scalar data.
/// The application is responsible for confining all untrusted programs.</summary>
public interface IPdfXfaRenderingScripts
{
    bool Allow(PdfXfaScriptNotice action);
    PdfXfaScriptResult Run(PdfXfaScriptRequest request);
}

public sealed partial class PdfDocument
{
    /// <summary>Present only when the explicit catalog rendering path was selected.</summary>
    public PdfXfaRenderingStatus? XfaRendering { get; private set; }

    /// <summary>Honor the 7.7.2 NeedsRendering flag on first open. A missing
    /// or false flag keeps the stored pages. Only an explicit grant can replace
    /// populated pages or widgets. Programs require a second, separate host.
    /// The caller retains the input stream and owns the optional host.</summary>
    public static PdfDocument OpenWithXfaRendering(Stream stream, Func<PdfXfaRenderingNotice, bool> approve,
        IPdfXfaRenderingScripts? scripts = null, string? password = null, CancellationToken token = default)
    {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentNullException.ThrowIfNull(approve);
        token.ThrowIfCancellationRequested();
        var source = ReadSource(stream, password, null, null);
        var doc = new PdfDocument(source, initializeXfa: false);
        try
        {
            var outcome = doc.RegenerateOnOpen(approve, scripts, token);
            if (outcome is PdfXfaRenderingStatus.InvalidLayout or PdfXfaRenderingStatus.ScriptDeclined)
            {
                // A failed attempt can have materialized form data or changed
                // working instance values. Rebuild only from the stored objects.
                doc.Dispose();
                doc = new PdfDocument(source, initializeXfa: false);
            }
            token.ThrowIfCancellationRequested();
            doc.XfaRendering = outcome;
            return doc.PrepareSignedHistory(password, null);
        }
        catch
        {
            doc.Dispose();
            throw;
        }
    }

    PdfXfaRenderingStatus RegenerateOnOpen(Func<PdfXfaRenderingNotice, bool> approve,
        IPdfXfaRenderingScripts? scripts, CancellationToken token)
    {
        var flag = file.Resolve(file.Catalog.Get("NeedsRendering"));
        if (flag is null or false) return PdfXfaRenderingStatus.NotRequested;
        if (flag is not true) return PdfXfaRenderingStatus.InvalidFlag;
        if (!HasXfa) return PdfXfaRenderingStatus.MissingForm;
        if (!RequirementAssessment.CanPresent || scripts != null && !AccessRights.CanCopy)
            return PdfXfaRenderingStatus.Restricted;
        var notice = new PdfXfaRenderingNotice(pages.Count,
            pages.Any(p => p.Page.Get("Contents") != null), pages.Any(p => p.Page.Get("Annots") != null), Version);
        token.ThrowIfCancellationRequested();
        if (!approve(notice)) return PdfXfaRenderingStatus.Declined;
        token.ThrowIfCancellationRequested();
        try
        {
            var opening = scripts == null ? null : new XfaOpening(scripts, file.Warnings, token);
            datasetValues = ReadDataset(out var layout, prepareLayout: true,
                configuration: opening == null ? null : opening.Configure);
            if (layout == null || xfaMerge == null) return PdfXfaRenderingStatus.InvalidLayout;
            RequireXdp(token);
            if (opening != null && !opening.Apply(xfaMerge)) return PdfXfaRenderingStatus.ScriptDeclined;
            token.ThrowIfCancellationRequested();
            var sheets = layout.Pages();
            if (!sheets.Any(sheet => sheet.Boxes.Count != 0)) return PdfXfaRenderingStatus.InvalidLayout;
            if (layout.SkippedImages) file.Warnings.Add("Skipped unsupported or invalid XFA image");
            token.ThrowIfCancellationRequested();
            xfaOriginalPage = pages[0];
            initialSheets = sheets;
            SetXfaSheets(sheets);
            file.Warnings.Add(opening == null
                ? "Regenerated XFA view with scripts and external references disabled"
                : "Regenerated XFA view with an explicit opening event host and no external references");
            return PdfXfaRenderingStatus.Rendered;
        }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or
            OverflowException or ArgumentException or XmlException)
        {
            file.Warnings.Add("XFA regeneration did not complete. Retained stored pages.");
            return PdfXfaRenderingStatus.InvalidLayout;
        }
    }
}
