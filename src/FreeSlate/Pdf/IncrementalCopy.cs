using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A rectangle in default PDF user space, before page rotation and UserUnit scaling.</summary>
public readonly record struct PdfPageRectangle(double Left,double Bottom,double Right,double Top);

/// <summary>Selected replacements on a one-based page. Unspecified entries retain their
/// previous values and inheritance. Rotation is an absolute clockwise angle in degrees.</summary>
public sealed record PdfPageEdit(int Page)
{
    public int? Rotation { get; init; }
    public double? UserUnit { get; init; }
    public PdfPageRectangle? MediaBox { get; init; }
    public PdfPageRectangle? CropBox { get; init; }
    public PdfPageRectangle? BleedBox { get; init; }
    public PdfPageRectangle? TrimBox { get; init; }
    public PdfPageRectangle? ArtBox { get; init; }
    /// <summary>Page-specific guideline styles. A null value removes
    /// that box's style. Undefined boundary guides remain hidden.</summary>
    public IReadOnlyDictionary<PdfPageBox,PdfBoxStyle?>? BoxStyles { get; init; }
    /// <summary>Select existing normal appearances on indirect printer's
    /// marks by the original, zero-based annotation index.</summary>
    public IReadOnlyDictionary<int,string>? PrinterMarkStates { get; init; }
    /// <summary>Append independent production marks after ordinary notes.
    /// Existing marks and their normal appearance states are retained.</summary>
    public IReadOnlyList<PdfPrinterMarkEdit>? PrinterMarks { get; init; }
    internal bool Paper => MediaBox != null || CropBox != null || BleedBox != null || TrimBox != null ||
        ArtBox != null || UserUnit != null || BoxStyles is { Count:>0 } || PrinterMarkStates is { Count:>0 } ||
        PrinterMarks is { Count:>0 };
}

/// <summary>Operations to put in a single incremental save. An empty request copies the
/// original bytes. A checked field, layer or collection operation uses this document's
/// current session. No operation changes the open document's source revision.</summary>
public sealed record PdfRevisionEdit
{
    /// <summary>Raise the effective catalog version in this save. An unchanged
    /// value by itself is a no-op. The source header stays byte-for-byte intact.</summary>
    public string? TargetVersion { get; init; }
    /// <summary>Use a stream directory and group eligible newly allocated
    /// objects. Existing objects retain their numbers and generations.</summary>
    public bool CompressObjects { get; init; }
    /// <summary>For PDF 1.7 classic updates only, store Prev using the
    /// indirect integer in Table 15. Some readers require the direct
    /// spelling of the worked examples. Defaults to direct.</summary>
    public bool LegacyIndirectPrevious { get; init; }
    /// <summary>Full replacement declarations for each supplied prefix. Other
    /// prefixes are retained. PDF 2.0 supports multiple entries per prefix.</summary>
    public IReadOnlyList<PdfDeveloperExtension>? ExtensionUpdates { get; init; }
    /// <summary>Replace all document requirements, or remove them with an empty list.
    /// Omit this property to leave the catalog entry unchanged.</summary>
    public IReadOnlyList<PdfRequirementDeclaration>? Requirements { get; init; }
    /// <summary>Refresh only these explicit reference XObjects. Their original
    /// links, matrices, clipping boundaries and group attributes are retained.</summary>
    public IReadOnlyList<PdfReferenceUpdate>? ReferencePages { get; init; }
    public IReadOnlyList<PdfPageEdit>? Pages { get; init; }
    public IReadOnlyList<PdfNoteEdit>? Notes { get; init; }
    public IReadOnlyList<PdfNoteChange>? NoteChanges { get; init; }
    public PdfMetadataEdit? Metadata { get; init; }
    public PdfArtworkPosterEdit? ArtworkPoster { get; init; }
    internal PdfArtworkMarkup? ArtworkMarkup { get; init; }
    public IReadOnlyList<PdfStructureEdit>? Structure { get; init; }
    /// <summary>Register supplied page or image sets and their Web Capture history offline.</summary>
    public IReadOnlyList<PdfCaptureEdit>? Captures { get; init; }
    internal PdfTrapDrawing? TrapDrawing { get; init; }
    internal PdfOpiEdit? OpiEdit { get; init; }
    internal PdfPartPlan? Parts { get; init; }
    internal IReadOnlyList<PdfAssociationEdit>? Associations { get; init; }
    public bool SaveFormValues { get; init; }
    public bool SaveLayerChanges { get; init; }
    public PdfCollectionSession? Collection { get; init; }
}

public sealed partial class PdfDocument
{
    /// <summary>Prepare all requested changes, then write the original file and a single
    /// update to an empty writable stream. The caller retains the stream. Old data,
    /// including earlier values and removed entries, remains in the output.</summary>
    public void WriteIncrementalCopy(Stream output, PdfRevisionEdit edit, CancellationToken cancellationToken = default)
        => WriteSave(output,edit,false,null,null,cancellationToken);

    byte[] IncrementalSuffix(PdfRevisionEdit edit,CancellationToken token)
    {
        var utc = DateTime.UtcNow;
        var plan = file.CreatePlan();
        if (Changes(plan,edit,utc,token) is not { } made) return [];
        if (edit.LegacyIndirectPrevious) RequireDocumentChange();
        var xmp = made.Protected ? null : UpdatePacketDates(utc,plan,made.Metadata,made.Version);
        if (edit.Associations is { } associations) BuildAssociationChanges(plan,associations,utc,token,ref xmp);
        token.ThrowIfCancellationRequested();
        return file.RevisionUpdate(utc,xmp,plan,touchInfo:!made.Protected,token:token,targetVersion:made.Version,compressObjects:edit.CompressObjects,
            legacyIndirectPrevious:edit.LegacyIndirectPrevious);
    }

    // Everything but the properties, the dates and associated files, which come last. Null if there is nothing to do.
    (PdfMetadataEdit? Metadata,string Version,bool Protected)? Changes(ObjectPlan plan,PdfRevisionEdit edit,DateTime utc,CancellationToken token)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        token.ThrowIfCancellationRequested();
        string target = edit.TargetVersion ?? Version;
        bool declaration = target != Version || edit.ExtensionUpdates is { Count:>0 };
        if (edit.Collection is { } collection && !collection.BelongsTo(this))
            throw new ArgumentException("The portfolio session belongs to a different PDF.",nameof(edit));
        var metadata = edit.Metadata is { Empty:false } ? edit.Metadata : null;
        if (metadata != null)
        {
            RequireDocumentChange();
            if (string.CompareOrdinal(target,"1.4") < 0)
                throw new NotSupportedException("Document metadata streams require PDF 1.4 or later.");
            if (metadata.CreationTime is { } time && time.Ticks % TimeSpan.TicksPerSecond != 0)
                throw new ArgumentException("PDF creation times must specify whole seconds.",nameof(edit));
        }
        bool fields = false;
        if (edit.SaveFormValues)
        {
            if (!AccessRights.CanFillForms) throw new UnauthorizedAccessException("PDF permissions prohibit form filling.");
            _ = DisplayFields;
            fields = fieldChanges.Any(p => !IsPassword(Binding(p.Key).Field));
            if (fields && HasXfa && xfaMerge != null) CheckXfaSave();
        }
        bool layers = edit.SaveLayerChanges && manualLayers.Count != 0;
        bool portfolio = edit.Collection?.Modified == true;
        bool comments = edit.ArtworkMarkup != null || edit.Notes is { Count:>0 } || edit.NoteChanges is { Count:>0 };
        bool references = edit.ReferencePages is { Count:>0 };
        bool structure = edit.Structure?.Any(item => item == null || !item.Empty) == true;
        bool captures = edit.Captures is { Count:>0 };
        if (edit.Associations==null && edit.Parts==null && edit.OpiEdit==null && edit.TrapDrawing==null && edit.ArtworkPoster==null && !captures && !structure && !references && !declaration && edit.Requirements == null && metadata == null && !fields && !layers && !portfolio && !comments && edit.Pages is not { Count:>0 }) return null;
        if (declaration) DeclareVersion(plan,target,edit.ExtensionUpdates,token);
        if (edit.Requirements is { } requirements) BuildRequirements(plan,requirements,target,token);
        if (edit.Pages is { Count:>0 } pageEdits) BuildPageChanges(plan,pageEdits,utc,token,target);
        if (edit.ArtworkMarkup is { } markup) BuildArtworkMarkup(plan,markup,utc,token);
        else if (comments) BuildNoteRevision(plan,edit.Notes ?? [],edit.NoteChanges ?? [],utc,token,target);
        if (edit.Pages is { Count:>0 } pageMarks) BuildPrinterMarks(plan,pageMarks,target,utc,token);
        if (layers) BuildLayerChanges(plan,token);
        if (edit.ArtworkPoster is { } poster) BuildArtworkPoster(plan,poster,edit,utc,token,target);
        if (structure) BuildStructureChanges(plan,edit.Structure!,target,utc,token);
        if (references)
        {
            RequireDocumentChange();
            new ReferenceCapture(this,plan,target,token).Apply(edit.ReferencePages!,null);
        }
        if (portfolio)
        {
            AuthorizeCollection(edit.Collection!.Original);
            new PortfolioWriter(this,edit.Collection,plan).Apply(utc,token);
        }
        if (captures) BuildCaptureChanges(plan,edit.Captures!,target,token);
        if (edit.TrapDrawing is { } drawing) BuildTrapChanges(plan,drawing,utc,token);
        if (edit.OpiEdit is { } opi) BuildOpiChanges(plan,opi,utc,token);
        if (edit.Parts is { } parts) BuildDocumentParts(plan,parts,token);
        token.ThrowIfCancellationRequested();
        if (fields)
        {
            BuildFormChanges(plan);
            if (HasXfa) BuildXfaChanges(plan);
        }
        if (metadata == null && edit.Associations==null && plan.Empty) return null;
        // Signed form and annotation changes have their own permission model. Do not
        // change unrelated document identifiers or timestamps in the body.
        return (metadata,target,(fields || comments) && ProtectedHistory);
    }

    void BuildPageChanges(ObjectPlan plan,IReadOnlyList<PdfPageEdit> edits,DateTime utc,CancellationToken token,string target)
    {
        if (!AccessRights.CanAssemble) throw new UnauthorizedAccessException("PDF permissions prohibit page assembly.");
        if (HasXfa) throw new NotSupportedException("Cannot replace page geometry in an XFA document.");
        _ = DisplayFields;
        if (ProtectedHistory || UnknownSignatures)
            throw new NotSupportedException("Cannot replace page geometry in a signed PDF.");
        if (edits.Count > pages.Count) throw new ArgumentException("Too many page changes.",nameof(edits));
        var seen = new HashSet<int>();
        foreach (var edit in edits)
        {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(edit);
            if (!seen.Add(edit.Page)) throw new ArgumentException("Repeated page change.",nameof(edits));
            var p = Page(edit.Page);
            var d = p.Page;
            if (d.Number == null || d.Stream != null || file.Name(d.Get("Type")) != "Page")
                throw new InvalidDataException("A page update requires an indirect page dictionary.");
            var changes = new Dict();
            if (edit.Rotation is int rotation)
            {
                if (rotation % 90 != 0) throw new ArgumentOutOfRangeException(nameof(edits),"Expected a multiple of 90 degrees.");
                int angle = (rotation % 360 + 360) % 360;
                if (angle != p.Rotation) changes["Rotate"] = angle;
            }
            if ((edit.PrinterMarkStates is { Count:>0 } || edit.PrinterMarks is { Count:>0 }) && !AccessRights.CanAnnotate)
                throw new UnauthorizedAccessException("PDF permissions prohibit changes to printer's marks.");
            if (edit.Paper)
            {
                if (!AccessRights.CanModify) throw new UnauthorizedAccessException("PDF permissions prohibit changes to page boundaries.");
                if (edit.UserUnit != null && string.CompareOrdinal(target,"1.6") < 0 ||
                    (edit.BleedBox != null || edit.TrimBox != null || edit.ArtBox != null) && string.CompareOrdinal(target,"1.3") < 0)
                    throw new NotSupportedException("Page property unavailable in this PDF version.");

                double[] SetBox(string key,PdfPageRectangle? rectangle,double[] fallback)
                {
                    if (rectangle is not { } r) return fallback;
                    double[] box = [r.Left,r.Bottom,r.Right,r.Top];
                    if (!box.All(double.IsFinite) || !(r.Left < r.Right && r.Bottom < r.Top))
                        throw new ArgumentOutOfRangeException(nameof(edits),"Expected a finite, nonempty page rectangle.");
                    // Explicit boundaries can enable guides even when their
                    // coordinates match a previously implicit default.
                    bool implicitBox = key == "CropBox" ? !p.HasCrop :
                        key != "MediaBox" && file.Rectangle(d.Get(key)).Length != 4;
                    if (implicitBox || !box.SequenceEqual(fallback)) changes[key] = box.Cast<object>().ToArray();
                    return box;
                }
                var media = SetBox("MediaBox",edit.MediaBox,p.MediaBox);
                // When no node defines CropBox its default follows the
                // *new* MediaBox. An explicit inherited crop stays fixed.
                var crop = SetBox("CropBox",edit.CropBox,ReferenceEquals(p.CropBox,p.MediaBox) ? media : p.CropBox);
                foreach (var (key,box) in new[] { ("BleedBox",edit.BleedBox),("TrimBox",edit.TrimBox),("ArtBox",edit.ArtBox) })
                    if (box.HasValue) SetBox(key,box,file.Rectangle(d.Get(key)) is { Length:4 } old ? old : crop);
                double prior = file.Num(d.Get("UserUnit"),1);
                double unit = edit.UserUnit ?? prior;
                if (!double.IsFinite(unit) || unit <= 0) throw new ArgumentOutOfRangeException(nameof(edits),"Invalid UserUnit.");
                if (unit != prior) changes["UserUnit"] = unit;
                for (int i = 0; i < 2; i++)
                {
                    double length = (Math.Min(media[i+2],crop[i+2])-Math.Max(media[i],crop[i]))*unit;
                    if (!(length > 0 && length <= 1e6))
                        throw new ArgumentOutOfRangeException(nameof(edits),"Page outside the supported visible extent.");
                }
            }
            if (edit.BoxStyles is { Count:>0 } styles) ChangeBoxStyles(d,changes,styles,target);
            if (edit.PrinterMarkStates is { Count:>0 } states && ChangePrinterStates(plan,d,states,target,utc,token) &&
                (d.Get("LastModified") != null || d.Get("PieceInfo") != null))
                changes["LastModified"] = InfoStamp(utc);
            if (changes.Count == 0) continue;
            var patch = plan.Patch(d);
            foreach (var (key,value) in changes) patch[key] = value;
            if (d.Get("LastModified") != null || d.Get("PieceInfo") != null)
                patch["LastModified"] = InfoStamp(utc);
        }
    }
}
