using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Author declarations in the catalog's Legal dictionary and an
/// independent inventory of the reachable objects in the selected save.
/// Does not establish legal effect or execute active content.</summary>
public sealed record PdfLegalAttestation(string Text, IReadOnlyDictionary<string,int> Declared,
    bool? OptionalContent, IReadOnlyDictionary<string,int> Observed, bool ObservedOptionalContent,
    IReadOnlyList<string> Differences);

public sealed partial class PdfDocument
{
    PdfLegalAttestation? attestation;
    public PdfLegalAttestation? LegalAttestation
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            if (file.Catalog.Get("Legal") == null) return null;
            return attestation ??= ReadAttestation();
        }
    }

    PdfLegalAttestation ReadAttestation(CancellationToken token = default)
    {
        var clause = Version == "2.0" ? "12.8.7" : "12.8.5";
        void Problem(string code, string message) => file.Violation(clause, code, message);
        var declaration = file.Dictionary(file.Catalog.Get("Legal"));
        if (declaration is not { Stream: null })
        {
            if (file.Resolve(file.Catalog.Get("Legal")) != null)
                Problem("LegalDictionary", "Expected a legal attestation dictionary.");
            declaration = new Dict();
        }
        string[] names = ["JavaScriptActions", "LaunchActions", "URIActions", "MovieActions", "SoundActions",
            "HideAnnotationActions", "GoToRemoteActions", "AlternateImages", "ExternalStreams", "TrueTypeFonts",
            "ExternalRefXobjects", "ExternalOPIdicts", "NonEmbeddedFonts", "DevDepGS_OP", "DevDepGS_HT",
            "DevDepGS_TR", "DevDepGS_UCR", "DevDepGS_BG", "DevDepGS_FL", "Annotations"];
        Dictionary<string,int> declared = [];
        foreach (var key in names)
            if (file.Resolve(declaration.Get(key)) is { } raw)
            {
                if (file.IntegerValue(raw)) declared[key] = (int)(double)raw;
                else Problem("LegalCount", "Expected a nonnegative integer for " + key + ".");
            }
        if (file.Resolve(declaration.Get("OptionalContent")) is not (null or bool))
            Problem("LegalOptionalContent", "OptionalContent must be a Boolean.");
        if (file.Resolve(declaration.Get("Attestation")) is not (null or byte[]))
            Problem("LegalText", "Expected an attestation text string.");
        if (file.Validating && file.Resolve(declaration.Get("Attestation")) is byte[] text)
            file.CheckedText(text);
        var optional = file.Resolve(declaration.Get("OptionalContent")) as bool?;
        var totals = names.ToDictionary(x => x, _ => 0);
        bool hasOc = file.Catalog.Get("OCProperties") != null;
        HashSet<object> seen = new(ReferenceEqualityComparer.Instance);
        HashSet<Dict> annotations = [], graphics = [], fonts = [];
        int remaining = 1_000_000;
        var pending = new Stack<object?>();
        void Step()
        {
            token.ThrowIfCancellationRequested();
            file.ValidationToken.ThrowIfCancellationRequested();
            if (--remaining < 0) throw new InvalidDataException("Legal attestation inventory limit.");
        }
        void Queue(object? raw)
        {
            Step();
            if (raw is Dict or object?[] or Reference) pending.Push(raw);
        }
        Queue(file.Catalog);
        while (pending.TryPop(out var raw))
        {
            var value = file.Resolve(raw);
            if (value is not (Dict or object?[]) || !seen.Add(value)) continue;
            if (value is object?[] items)
            {
                foreach (var item in items) Queue(item);
                continue;
            }
            var d = (Dict)value;
            string type = file.Name(d.Get("Type")), subtype = file.Name(d.Get("Subtype"));
            string? action = file.Name(d.Get("S")) switch
            {
                "JavaScript" => "JavaScriptActions", "Launch" => "LaunchActions",
                "URI" => "URIActions", "Movie" => "MovieActions", "Sound" => "SoundActions",
                "Hide" => "HideAnnotationActions", "GoToR" => "GoToRemoteActions", _ => null
            };
            if (action != null && type is "" or "Action") totals[action]++;
            if (type == "Annot") annotations.Add(d);
            if (type == "Page")
                foreach (var entry in file.Array(d.Get("Annots")))
                {
                    Step();
                    if (file.Dictionary(entry) is { } ann) annotations.Add(ann);
                }
            if (type is "OCG" or "OCMD" || d.Get("OC") != null) hasOc = true;
            if (type == "ExtGState") graphics.Add(d);
            if (type == "Font" && subtype is not ("CIDFontType0" or "CIDFontType2")) fonts.Add(d);
            if (file.Dictionary(d.Get("ExtGState")) is { Stream: null } states)
                foreach (var obj in states.Values)
                {
                    Step();
                    if (file.Dictionary(obj) is { } state) graphics.Add(state);
                }
            if (d.Stream != null)
            {
                if (d.Get("F") != null) totals["ExternalStreams"]++;
                if (subtype == "Image") totals["AlternateImages"] = checked(totals["AlternateImages"] + file.Array(d.Get("Alternates")).Length);
                if (subtype == "Form" && d.Get("Ref") != null) totals["ExternalRefXobjects"]++;
                if (d.Get("OPI") != null) totals["ExternalOPIdicts"]++;
            }
            if (type == "Annot" && d.Get("OPI") != null) totals["ExternalOPIdicts"]++;
            foreach (var child in d.Values) Queue(child);
        }
        totals["Annotations"] = annotations.Count;
        foreach (var state in graphics)
            foreach (var key in new[] { "OP", "HT", "TR", "UCR", "BG", "FL" })
                if (state.Get(key) != null) totals["DevDepGS_" + key]++;
        foreach (var font in fonts)
        {
            string subtype = file.Name(font.Get("Subtype"));
            if (subtype == "Type3") continue;
            if (subtype == "TrueType") totals["TrueTypeFonts"]++;
            var physical = subtype == "Type0" ? file.Dictionary(file.Array(font.Get("DescendantFonts")).FirstOrDefault()) : font;
            var descriptor = file.Dictionary(physical?.Get("FontDescriptor"));
            if (descriptor == null || descriptor.Get("FontFile") == null && descriptor.Get("FontFile2") == null &&
                descriptor.Get("FontFile3") == null) totals["NonEmbeddedFonts"]++;
        }
        var differences = names.Where(k => declared.GetValueOrDefault(k) != totals[k]).ToList();
        if (hasOc != (optional ?? false)) differences.Add("OptionalContent");
        return new(file.Text(declaration.Get("Attestation")), declared.AsReadOnly(), optional,
            totals.AsReadOnly(), hasOc, differences.AsReadOnly());
    }

    // A certification adds no visible content. Inventory the original
    // reachable graph, retaining the author's existing text and full
    // declarations unless a new statement is explicitly supplied.
    void PrepareAttestation(ObjectPlan plan, string? statement, CancellationToken token)
    {
        if (statement is { Length: > 32767 })
            throw new ArgumentOutOfRangeException(nameof(statement), "Attestation text is too long.");
        var existing = file.Dictionary(file.Catalog.Get("Legal"));
        if (existing != null && statement == null) return;
        var declaration = existing?.Number != null ? plan.Patch(existing) : ObjectPlan.Copy(existing);
        if (existing == null)
        {
            var inventory = ReadAttestation(token);
            foreach (var (key, count) in inventory.Observed)
                if (count != 0) declaration[key] = count;
            if (inventory.ObservedOptionalContent) declaration["OptionalContent"] = true;
        }
        if (statement != null) declaration["Attestation"] = PdfFile.TextBytes(statement);
        if (existing?.Number == null) plan.Patch(file.Catalog)["Legal"] = declaration;
    }

    void ValidateAttestation(PdfDiagnostics diagnostics)
    {
        if (LegalAttestation is not { } item) return;
        // A declared count can be from the signed save, while later
        // permitted annotations change today's observable inventory.
        string clause = Version == "2.0" ? "12.8.7" : "12.8.5";
        foreach (var key in item.Differences)
            diagnostics.Add(clause, "LegalInventory", $"The current object inventory differs for {key}.", "Warning");
    }
}
