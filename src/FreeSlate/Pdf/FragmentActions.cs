using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Caller-authorized local bytes for one decoded fdf parameter.
/// The URI is only a case-sensitive lookup key. No filesystem or network access.</summary>
public sealed record PdfFragmentInput(string Uri, ReadOnlyMemory<byte> Data, bool Xfdf = false);

public sealed partial class PdfDocument
{
    /// <summary>Resolve the current document's fragment in order and import only the
    /// form data explicitly supplied for its fdf steps. All field changes are
    /// rolled back if an import or a later step fails. No attachment is opened.</summary>
    public IReadOnlyList<PdfFragmentStep> ApplyFragment(string fragment, IEnumerable<PdfFragmentInput> inputs,
        CancellationToken cancellationToken = default) =>
        ApplyInputFragment(fragment, null, inputs, cancellationToken);

    /// <summary>Apply a fragment after the host has processed the opening
    /// action and selected a page. An explicit page parameter takes priority.
    /// Only caller-supplied imports run. A failed step rolls all of them back.</summary>
    public IReadOnlyList<PdfFragmentStep> ApplyOpeningFragment(string fragment, int page,
        IEnumerable<PdfFragmentInput> inputs, CancellationToken cancellationToken = default) =>
        ApplyInputFragment(fragment, page, inputs, cancellationToken);

    IReadOnlyList<PdfFragmentStep> ApplyInputFragment(string fragment, int? page,
        IEnumerable<PdfFragmentInput> inputs, CancellationToken cancellationToken)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(fragment);
        ArgumentNullException.ThrowIfNull(inputs);
        if (inActionCallback) throw new InvalidOperationException("Reentrant PDF field edit.");
        cancellationToken.ThrowIfCancellationRequested();
        if (page.HasValue) Page(page.Value);
        var data = new Dictionary<string,(byte[] Data, bool Xfdf)>(StringComparer.Ordinal);
        int budget = PdfFile.Limit;
        foreach (var item in inputs)
        {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(item);
            if (string.IsNullOrEmpty(item.Uri) || item.Uri.Length > 65536 || item.Uri.Any(char.IsControl) ||
                !System.Uri.TryCreate(item.Uri,UriKind.RelativeOrAbsolute,out _))
                throw new ArgumentException("Expected a PDF fragment input URI.",nameof(inputs));
            if (data.Count >= 256 || (budget -= item.Data.Length) < 0)
                throw new InvalidDataException("PDF fragment input limit.");
            if (!data.TryAdd(item.Uri,(item.Data.ToArray(),item.Xfdf)))
                throw new ArgumentException("Duplicate PDF fragment input.",nameof(inputs));
        }
        int processing = PdfFile.Limit;
        SavedFields? old = null;
        void Import(string uri)
        {
            if (!data.TryGetValue(uri,out var entry))
                throw new InvalidDataException("No matching PDF fragment input.");
            if (!AccessRights.CanFillForms) throw new UnauthorizedAccessException("PDF permissions prohibit form filling.");
            // Charge repeated imports too. A small URI can point to a large file.
            if ((processing -= entry.Data.Length) < 0) throw new InvalidDataException("PDF fragment import limit.");
            old ??= CaptureFields();
            using var stream = new MemoryStream(entry.Data,writable:false);
            if (entry.Xfdf) ReadXfdf(stream);
            else ReadFdf(stream);
        }
        try
        {
            var steps = FragmentSteps(fragment,Import,cancellationToken,page ?? 1);
            cancellationToken.ThrowIfCancellationRequested();
            return steps;
        }
        catch
        {
            if (old != null) RestoreFields(old);
            throw;
        }
    }

    /// <summary>Explicitly open the one local PDF selected by ef and resolve its
    /// remaining fragment in the child document. A later ef requires another
    /// explicit decision. The caller owns the returned document.</summary>
    public PdfDocument OpenFragmentAttachment(string fragment, out IReadOnlyList<PdfFragmentStep> childSteps,
        string? password = null, CancellationToken cancellationToken = default)
    {
        var selection = ResolveFragment(fragment,cancellationToken).LastOrDefault();
        if (selection is not { Parameter:"ef", Resolved:true, AttachmentIndex:int index })
            throw new InvalidDataException("Missing local PDF fragment target.");
        cancellationToken.ThrowIfCancellationRequested();
        if (portfolioDepth >= 16) throw new InvalidDataException("PDF collection nesting limit.");
        var child = OpenCollectionBytes(ReadAttachment(index),password);
        try
        {
            childSteps = child.ResolveFragment(selection.EmbeddedFragment ?? "",cancellationToken);
            return child;
        }
        catch
        {
            child.Dispose();
            throw;
        }
    }

    // Annex O expresses zoom, viewrect and highlight offsets from the top left
    // of the displayed page in default user units. The view parameter instead
    // uses the ordinary explicit destination coordinate system.
    PdfFragmentStep DisplayStep(PdfFragmentStep step, int initialPage)
    {
        if (!step.Resolved || PageCount == 0) return step;
        int n = step.Page ?? initialPage;
        if (step.Destination != null)
            return step with { Target = ViewTarget(step.Destination) };
        if (step.Parameter is "page" or "structelem" or "search")
            return step with { Target = new(n,"XYZ",0,0) };
        if (step.Values is not { } values) return step;
        var matrix = Page(n).Transform;
        double scale = Math.Sqrt(matrix.A*matrix.A + matrix.B*matrix.B);
        double At(int i) => values[i]*scale;
        if (step.Parameter=="zoom")
        {
            double? left = values.Count == 3 ? At(1) : null, top = values.Count == 3 ? At(2) : null;
            double zoom = values[0]/100;
            if (!double.IsFinite((left ?? 0)+(top ?? 0)) || zoom <= 0)
                throw new FormatException("Invalid fragment zoom.");
            return step with { Target = new(n,"XYZ",left,top,zoom) };
        }
        PdfViewBox area;
        if (step.Parameter=="viewrect") area = new(At(0),At(1),At(2),At(3));
        else if (step.Parameter=="highlight")
            area = new(Math.Min(At(0),At(1)),Math.Min(At(2),At(3)),Math.Abs(At(0)-At(1)),Math.Abs(At(2)-At(3)));
        else return step;
        if (!area.Valid) throw new FormatException("Invalid fragment rectangle.");
        return step.Parameter=="highlight" ? step with { Highlight = area } :
            step with { Target = new(n,"FitR",Rectangle:area) };
    }
}
