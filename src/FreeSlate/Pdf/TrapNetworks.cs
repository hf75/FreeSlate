using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One normal trap appearance. Region references point to embedded
/// job-ticket objects and are never interpreted as filenames or commands.</summary>
public sealed record PdfTrapAppearance(string State, string ProcessColorModel, IReadOnlyList<string> Colorants,
    IReadOnlyList<int> Regions, string Styles, bool Selected)
{
    public IReadOnlyList<string> AvailableColorants() =>
        ProcessInks(ProcessColorModel).Concat(Colorants).Distinct(StringComparer.Ordinal).ToArray();

    internal static string[] ProcessInks(string model)=>model switch
    {
        "DeviceGray"=>["Black"],
        "DeviceRGB"=>["Red","Green","Blue"],
        "DeviceCMY"=>["Cyan","Magenta","Yellow"],
        "DeviceRGBK"=>["Red","Green","Blue","Black"],
        "DeviceCMYK"=>["Cyan","Magenta","Yellow","Black"],
        _=>[]
    };
}

public sealed record PdfTrapNetwork(int AnnotationIndex, string State, string Status, string LastModified,
    int? Revision, IReadOnlyList<PdfTrapAppearance> Alternatives, IReadOnlyList<string> Findings)
{
    public IReadOnlyList<string> SubstitutedFonts { get; init; } = [];
}

public sealed partial class PdfDocument
{
    readonly Dictionary<int, IReadOnlyList<PdfTrapNetwork>> pageTraps = [];

    /// <summary>Stored trap networks and appearance changes since creation.
    /// A date alone permits only a date comparison, without a content proof.</summary>
    public IReadOnlyList<PdfTrapNetwork> TrapNetworks(int page)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        CheckExtraction();
        return ReadTraps(page);
    }

    // The writer and the verifier must enumerate precisely the same
    // dependencies. Shared form and resource dictionaries are walked once.
    IEnumerable<object> TrapDependencies(PdfPage page,Action step)
    {
        var contents=page.Page.Get("Contents");
        if (file.Resolve(contents) is object?[] streams)
        {
            foreach (var stream in streams)
            {
                step();
                if (stream!=null) yield return stream;
            }
        }
        else if (contents!=null) yield return contents;
        var pending=new Queue<Dict>();
        var visited=new HashSet<Dict>();
        if (page.Resources!=null) pending.Enqueue(page.Resources);
        while (pending.TryDequeue(out var resources))
        {
            step();
            if (!visited.Add(resources)) continue;
            foreach (var (key,value) in resources)
            {
                step();
                if (key=="ProcSet" || file.Dictionary(value) is not { } entries) continue;
                foreach (var entry in entries.Values)
                {
                    step();
                    if (entry==null) continue;
                    yield return entry;
                    if (key!="XObject" || file.Dictionary(entry) is not { } obj) continue;
                    if (obj.Get("OPI") is { } opi) yield return opi;
                    if (file.Name(obj.Get("Subtype"))=="Form" && file.Dictionary(obj.Get("Resources")) is { } nested)
                        pending.Enqueue(nested);
                }
            }
        }
    }

    IReadOnlyList<PdfTrapNetwork> ReadTraps(int number)
    {
        if (pageTraps.TryGetValue(number, out var saved)) return saved;
        var page = Page(number);
        var list = file.Array(page.Page.Get("Annots"));
        var result = new List<PdfTrapNetwork>();
        int budget = 1_000_000;
        void Step()
        {
            file.ValidationToken.ThrowIfCancellationRequested();
            if (--budget < 0) throw new InvalidDataException("Trap network inventory limit.");
        }
        for (int i = 0; i < list.Length; i++)
        {
            Step();
            if (file.Dictionary(list[i]) is not { } trap || file.Name(trap.Get("Subtype")) != "TrapNet") continue;
            var state = file.Name(trap.Get("AS"));
            string modified = file.Text(trap.Get("LastModified"));
            var revision = file.ObjectRevision(trap.Number);
            bool obsolete = false, date = trap.Get("LastModified") != null;
            HashSet<string> errors = [];
            void Error(string code, string message, string clause = "14.11.6.2")
            {
                if (errors.Add(code)) file.ContentViolation(clause, "annotation." + code, message, trap.Number);
            }

            var definitions = new List<(string Name, Dict Item)>();
            var appearances = new List<PdfTrapAppearance>();
            var normal = file.Dictionary(file.Dictionary(trap.Get("AP"))?.Get("N"));
            if (normal?.Stream != null) definitions.Add((state, normal));
            else if (normal != null)
                foreach (var (name, value) in normal)
                {
                    Step();
                    if (file.Dictionary(value) is not { Stream: not null } stream)
                        Error("trapAppearance", "Expected a normal trap appearance stream.", "14.11.6.3");
                    else definitions.Add((name, stream));
                }
            foreach (var (name, form) in definitions)
            {
                Step();
                string pcm = file.Name(form.Get("PCM"));
                if (file.Name(form.Get("Subtype")) != "Form" ||
                    pcm is not ("DeviceGray" or "DeviceRGB" or "DeviceCMYK" or "DeviceCMY" or "DeviceRGBK" or "DeviceN"))
                    Error("trapProcess", "Every trap appearance requires a form and process colour model.", "14.11.6.3");
                var names = new List<string>();
                if (file.Resolve(form.Get("SeparationColorNames")) is object?[] colors)
                {
                    foreach (var value in colors)
                    {
                        Step();
                        if (file.Resolve(value) is string ink) names.Add(ink);
                        else Error("trapColorants", "Expected separation colourant names.", "14.11.6.3");
                    }
                }
                else if (form.Get("SeparationColorNames") != null)
                    Error("trapColorants", "Expected an array of colourant names.", "14.11.6.3");
                else names.AddRange(PdfTrapAppearance.ProcessInks(pcm));
                var refs = new List<int>();
                if (file.Resolve(form.Get("TrapRegions")) is object?[] regions)
                {
                    foreach (var value in regions)
                    {
                        Step();
                        if (value is Reference r && file.Resolve(r) is Dict { Stream: null } region &&
                            file.Resolve(region.Get("Type")) is (null or "TrapRegion")) refs.Add(r.Id);
                        else Error("trapRegion", "A trap region must reference an embedded job-ticket object.", "14.11.6.3");
                    }
                }
                else if (form.Get("TrapRegions") != null)
                    Error("trapRegion", "Expected a trap region array.", "14.11.6.3");
                if (file.Resolve(form.Get("TrapStyles")) is not (null or byte[]))
                    Error("trapStyles", "TrapStyles must be a text string.", "14.11.6.3");
                appearances.Add(new(name, pcm, names.AsReadOnly(), refs.AsReadOnly(), file.Text(form.Get("TrapStyles")), name == state));
            }
            if (i != list.Length-1 || file.Num(trap.Get("F")) != 68 || state.Length == 0 || !appearances.Any(a => a.Selected))
                errors.Add("trapSelection");
            var substitutions=new List<string>();
            if (file.Resolve(trap.Get("FontFauxing")) is object?[] fonts)
            {
                foreach (var font in fonts)
                {
                    Step();
                    if (file.Dictionary(font) is not { Stream: null } d || file.Name(d.Get("Type")) != "Font")
                        Error("trapFont", "Expected the substituted font dictionaries.");
                    else substitutions.Add(file.Name(d.Get("BaseFont")));
                }
            }
            else if (trap.Get("FontFauxing") != null) Error("trapFont", "Expected a FontFauxing array.");
            if (date)
            {
                if (!file.ValidDate(file.Resolve(trap.Get("LastModified"))))
                    Error("trapDate", "Invalid trap modification date.");
                if (trap.Get("Version") != null || trap.Get("AnnotStates") != null) errors.Add("trapVersion");
                var generated = PdfMetadataDate.Parse(modified, true)?.UtcTicks;
                var changed = PdfMetadataDate.Parse(file.Text(page.Page.Get("LastModified")), true)?.UtcTicks;
                if (changed > generated) obsolete = true;
            }
            else if (file.Resolve(trap.Get("Version")) is object?[] version &&
                file.Resolve(trap.Get("AnnotStates")) is object?[] states)
            {
                HashSet<Reference> pending = [];
                List<object?> direct = [];

                void Track(object? raw)
                {
                    Step();
                    if (raw is Reference r)
                    {
                        pending.Add(r);
                        if (file.ObjectRevision(r.Id) > revision) obsolete = true;
                    }
                    else if (raw != null) direct.Add(raw);
                }

                bool Equivalent(object? a, object? b, int depth)
                {
                    Step();
                    if (depth > 64) throw new InvalidDataException("Trap object depth limit.");
                    if (a is byte[] x && b is byte[] y) return x.AsSpan().SequenceEqual(y);
                    if (a is object?[] one && b is object?[] two)
                    {
                        if (one.Length != two.Length) return false;
                        for (int j = 0; j < one.Length; j++) if (!Equivalent(one[j], two[j], depth+1)) return false;
                        return true;
                    }
                    if (a is Dict p && b is Dict q)
                        return p.Count == q.Count && p.All(k => q.TryGetValue(k.Key, out var value) &&
                            Equivalent(k.Value, value, depth+1));
                    return Equals(a,b);
                }
                foreach (var resource in TrapDependencies(page,Step)) Track(resource);
                foreach (var item in version)
                {
                    Step();
                    if (item is Reference r)
                    {
                        if (file.Resolve(r) == null || !pending.Remove(r)) obsolete = true;
                    }
                    else
                    {
                        int found = direct.FindIndex(v => Equivalent(v,item,0));
                        if (found < 0) obsolete = true;
                        else direct.RemoveAt(found);
                    }
                }
                if (pending.Count != 0 || direct.Count != 0 || states.Length != list.Length-1) obsolete = true;
                for (int j = 0, k = 0; j < list.Length && k < states.Length; j++)
                {
                    Step();
                    if (j == i) continue;
                    var value = file.Resolve(file.Dictionary(list[j])?.Get("AS"));
                    if (!Equals(value, file.Resolve(states[k++])) || value is not (null or string)) obsolete = true;
                }
            }
            else errors.Add("trapVersion");
            if (obsolete) Error("trapObsolete", "The page no longer matches the saved trap network.");
            string status = obsolete ? "Stale" : errors.Count > 0 ? "Invalid" :
                date ? "DateOnly" : revision.HasValue ? "Matched" : "Unverified";
            result.Add(new(i, state, status, modified, revision, appearances.AsReadOnly(),
                errors.Order(StringComparer.Ordinal).ToList().AsReadOnly()) { SubstitutedFonts=substitutions.AsReadOnly() });
        }
        return pageTraps[number] = result.AsReadOnly();
    }

    void ValidateTraps(PdfDiagnostics diagnostics)
    {
        var before = diagnostics.Page;
        try
        {
            for (int page = 1; page <= PageCount; page++)
            {
                diagnostics.Cancellation.ThrowIfCancellationRequested();
                diagnostics.Page = page;
                _ = ReadTraps(page);
            }
        }
        finally { diagnostics.Page = before; }
    }
}
