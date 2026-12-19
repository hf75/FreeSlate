namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 7.8.3. Never merge dictionaries by key. Finding a Resources entry
    // selects a whole dictionary, even when it is empty. A glyph without
    // local resources can reach the page via its font, never via an
    // enclosing form. PDF 2.0 correction 128 adds the stream itself first.
    internal Dict? LocalProgramResources(Dict stream, bool glyph = false, Dict? font = null)
    {
        if (glyph && Version != "2.0") return font;
        if (!glyph && Version is "1.0" or "1.1" && Name(stream.Get("Subtype"))=="Form")
            return null;
        return Dictionary(stream.Get("Resources")) is { Stream:null } local ? local : font;
    }

    Dictionary<Dict,HashSet<object>>? legacyResources;
    int legacyWork = 1_000_000;

    // Table 95. Lookup on the page has already succeeded. In a legacy
    // form, an additional local declaration for the very same object
    // needs to retain its name in that category. Compare object identity.
    internal void LegacyFormName(int? owner, string category, string key, Dict names, object value)
    {
        if (Version == "1.0" && category == "XObject" && value is Dict xobject &&
            Name(xobject.Get("Subtype")) == "Form" && Resolve(xobject.Get("Name")) is string name &&
            name != key && Resolve(names.Get(name)) != value)
            ContentViolation("8.10.2","content.form.binding","Form Name does not identify this object.",xobject.Number);
        if (owner == null || cache.GetValueOrDefault(owner.Value) is not Dict { Stream:not null } form ||
            Name(form.Get("Subtype")) != "Form") return;
        var local = Dictionary(Dictionary(form.Get("Resources"))?.Get(category));
        if (local != null)
        {
            if (Resolve(local.Get(key)) == value) return;
            legacyResources ??= [];
            if (!legacyResources.TryGetValue(local,out var declared))
            {
                declared = new(ReferenceEqualityComparer.Instance);
                foreach (var raw in local.Values)
                {
                    if (--legacyWork < 0) throw new InvalidDataException("PDF form resource comparison limit.");
                    if (Resolve(raw) is { } item) declared.Add(item);
                }
                legacyResources.Add(local,declared);
            }
            if (declared.Contains(value))
            {
                ContentViolation("8.10.2","content.form.alias","Match shared form and page resource names.",owner);
                return;
            }
        }
        diagnostics?.Advise("LegacyFormResources","Prefer to repeat page resource names on early forms.",owner,"8.10.2");
    }

    // Display and diagnostics share this fallback. Independent local
    // dictionaries required in 2.0 are checked separately at the source.
    internal Dict ProgramResources(Dict stream, Dict pageResources, bool glyph = false, Dict? font = null) =>
        LocalProgramResources(stream,glyph,font) ?? pageResources;
}
