using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Markup tied to the identity of a stored 3D view.</summary>
public enum PdfArtworkMarkupKind { Text, Square, Circle, Line, Projection }

/// <summary>Line endpoints in the page's default user space, before rotation.</summary>
public readonly record struct PdfArtworkMarkupLine(double StartX, double StartY, double EndX, double EndY);

/// <summary>PDF 2.0 geometry and text position for a 3DC comment in world space.
/// Supply Columns and Rows together to limit the displayed text box.</summary>
public sealed record PdfArtworkNoteAnchor(PdfPoint3 Position, PdfPoint3 TextPosition,
    string? Node = null, string? Title = null, double TextSize = 12, int? Columns = null, int? Rows = null);

/// <summary>A new comment on a stored view. To modify an existing entry, use
/// a record copy of the value returned by ArtworkMarkups. Deletion unlinks the
/// entry from the current revision. Earlier revisions still contain its bytes.</summary>
public sealed record PdfArtworkMarkup(int MediaIndex, PdfArtworkView View, PdfArtworkMarkupKind Kind,
    PdfPageRectangle Rectangle, string Author, string Contents)
{
    public PdfPoint3 Color { get; init; } = new(1, .78, .18);
    public double StrokeWidth { get; init; } = 1;
    /// <summary>Omit on a new Line to use the diagonal of Rectangle.</summary>
    public PdfArtworkMarkupLine? Line { get; init; }
    public PdfArtworkNoteAnchor? Anchor { get; init; }
    public bool Delete { get; init; }

    public int? AnnotationIndex { get; internal init; }
    public int? ObjectNumber { get; internal init; }
    public int? MeasurementObject { get; internal init; }
    public string? Name { get; internal init; }
    internal Dict? Annotation { get; init; }
    internal Dict? Measurement { get; init; }
    internal PdfArtworkSession? Selection { get; init; }

    /// <summary>Bind a new annotation to the current unmodified preset.
    /// The session must still be at that preset when saving.</summary>
    public static PdfArtworkMarkup AtCurrentView(PdfArtworkSession session, PdfArtworkMarkupKind kind,
        PdfPageRectangle rectangle, string author, string contents)
    {
        ArgumentNullException.ThrowIfNull(session);
        if (!session.AtPreset) throw new InvalidOperationException("Select a stored 3D view first.");
        return new(session.Artwork.MediaIndex, session.Current!, kind, rectangle, author, contents)
            { Selection = session };
    }
}

public sealed partial class PdfDocument
{
    readonly record struct MarkupContext(PdfArtwork Artwork, Dict Owner, Dict Page, Dict View,
        int PageNumber, object?[] Entries);

    MarkupContext MarkupView(int mediaIndex, PdfArtworkView selected)
    {
        CheckExtraction();
        ArgumentNullException.ThrowIfNull(selected);
        if ((uint)mediaIndex >= Media.Count || Media[mediaIndex].Type != "3D")
            throw new ArgumentOutOfRangeException(nameof(mediaIndex), "Expected a 3D annotation.");
        var artwork = Artwork(mediaIndex);
        if (selected.Source is not { Stream: null } view || !artwork.Views.Any(v => v.Source == view))
            throw new ArgumentException("The selected view does not belong to this 3D annotation.", nameof(selected));
        var media = Media[mediaIndex];
        var owner = MediaOwner(mediaIndex);
        var page = SourcePage(media.Page).Page;
        var entries = file.Array(page.Get("Annots"));
        if ((uint)media.AnnotationIndex >= entries.Length || file.Dictionary(entries[media.AnnotationIndex]) != owner ||
            entries.Length > 500000)
            throw new InvalidDataException("Invalid 3D annotation list.");
        return new(artwork, owner, page, view, media.Page, entries);
    }

    /// <summary>Editable note and shape types on the 3D annotation's own
    /// page. Matching uses the actual view object, even for identical cameras.
    /// The result includes PDF 2.0 projection notes with reciprocal links.</summary>
    public IReadOnlyList<PdfArtworkMarkup> ArtworkMarkups(int mediaIndex, PdfArtworkView view,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var context = MarkupView(mediaIndex, view);
        var measurements = new HashSet<Dict>();
        if (Version == "2.0")
        {
            var values = file.Array(context.View.Get("MA"));
            if (values.Length > 500000) throw new InvalidDataException("Excessive measurement list.");
            foreach (var value in values)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (file.Dictionary(value) is { } d && file.Name(d.Get("Subtype")) == "3DC")
                    measurements.Add(d);
            }
        }
        var result = new List<PdfArtworkMarkup>();
        int budget = 16_777_216;
        string Read(object? raw)
        {
            var text = file.Text(raw);
            if ((budget -= text.Length + 1) < 0) throw new InvalidDataException("Excessive 3D markup text.");
            return text;
        }
        string? title = file.Resolve(context.Owner.Get("NM")) is byte[] name ? Read(name) : null;
        bool Named(object? raw) => raw is byte[] bytes && title != null && Read(bytes) == title;
        PdfPoint3 Point(Dict d, string key, PdfPoint3 fallback = default) =>
            file.Array(d.Get(key)) is [var x, var y, var z] ? new(file.Num(x), file.Num(y), file.Num(z)) : fallback;
        for (int i = 0; i < context.Entries.Length; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (context.Entries[i] is not Reference address ||
                file.Dictionary(address) is not { Stream: null } annotation ||
                file.Dictionary(annotation.Get("ExData")) is not { Stream: null } data ||
                file.Rectangle(annotation.Get("Rect")) is not [var a, var b, var c, var d]) continue;
            var subtype = file.Name(annotation.Get("Subtype"));
            if (subtype is not ("Text" or "Square" or "Circle" or "Line" or "Projection")) continue;
            var kind = Enum.Parse<PdfArtworkMarkupKind>(subtype);
            Dict? measure = null;
            PdfArtworkNoteAnchor? anchor = null;
            if (kind == PdfArtworkMarkupKind.Projection)
            {
                if (file.Name(data.Get("Subtype")) != "3DM" || data.Get("M3DREF") is not Reference reference ||
                    file.Dictionary(reference) is not { Stream: null } md || !measurements.Contains(md) ||
                    md.Get("S") is not Reference reciprocal || reciprocal != address) continue;
                measure = md;
                var box = file.Array(md.Get("TB"));
                anchor = new(Point(md, "A1"), Point(md, "TP"),
                    md.Get("N1") == null ? null : Read(md.Get("N1")),
                    md.Get("TRL") == null ? null : Read(md.Get("TRL")),
                    file.Num(md.Get("TS"), 12), box.Length == 2 ? (int)file.Num(box[0]) : null,
                    box.Length == 2 ? (int)file.Num(box[1]) : null);
            }
            else
            {
                if (file.Name(data.Get("Subtype")) != "Markup3D" || file.Dictionary(data.Get("3DV")) != context.View)
                    continue;
                var parent = file.Resolve(data.Get("3DA"));
                if (parent != context.Owner && !Named(parent)) continue;
            }
            result.Add(new(mediaIndex, view, kind, new(a, b, c, d), Read(annotation.Get("T")),
                Read(annotation.Get("Contents") ?? measure?.Get("UT")))
            {
                Color = Point(measure ?? annotation, "C", PdfPoint3.White),
                StrokeWidth = file.Num(file.Dictionary(annotation.Get("BS"))?.Get("W"), 1),
                Line = kind == PdfArtworkMarkupKind.Line &&
                    file.Array(annotation.Get("L")) is [var x, var y, var z, var w]
                    ? new(file.Num(x), file.Num(y), file.Num(z), file.Num(w)) : null,
                Anchor = anchor, Name = annotation.Get("NM") == null ? null : Read(annotation.Get("NM")),
                AnnotationIndex = i, ObjectNumber = address.Id, MeasurementObject = measure?.Number,
                Annotation = annotation, Measurement = measure
            });
        }
        return result.AsReadOnly();
    }

    /// <summary>Append a single checked revision. The caller retains the
    /// destination and supplies the reopening credential for encrypted files.</summary>
    public PdfValidationReport WriteArtworkMarkupCopy(Stream output, PdfArtworkMarkup edit,
        string? password = null, X509Certificate2? recipient = null, bool compressObjects = false,
        Pdf20WritingPolicy policy = Pdf20WritingPolicy.Compatibility, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(edit);
        return WriteCheckedIncrementalCopy(policy, output,
            new PdfRevisionEdit { ArtworkMarkup = edit, CompressObjects = compressObjects },
            password, recipient, cancellationToken);
    }
}
