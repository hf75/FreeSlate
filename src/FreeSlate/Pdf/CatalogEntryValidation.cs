namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Only validate class-specific keys on an object reached through the
    // relevant owner. A private dictionary may spell any of these names.
    readonly Dictionary<Dict,int> livePages = [];
    static readonly HashSet<string> CatalogMaps = new(StringComparer.Ordinal)
    {
        "Extensions","Pages","PageLabels","Names","Dests","ViewerPreferences","Outlines","AA","URI","AcroForm",
        "StructTreeRoot","MarkInfo","SpiderInfo","PieceInfo","OCProperties","Perms","Legal","Collection","DSS","DPartRoot"
    };
    static readonly HashSet<string> PageMaps = new(StringComparer.Ordinal)
    {
        "BoxColorInfo","Group","Trans","AA","PieceInfo","SeparationInfo","PresSteps","DPart"
    };

    void CheckCatalogEntries(CancellationToken token)
    {
        var report = diagnostics!;
        var saved = (report.Page,report.ObjectNumber);
        report.Page = null;
        report.ObjectNumber = Catalog.Number;
        try
        {
            if (Catalog.Stream != null)
                Violation("7.7.2","CatalogStream","The catalog must be a dictionary without stream data.");
            foreach (var (key,raw) in Catalog)
            {
                token.ThrowIfCancellationRequested();
                if (Version != "2.0" && key is "DSS" or "DPartRoot" or "AF") continue;
                if (CatalogMaps.Contains(key))
                {
                    if (Resolve(raw) is not { } target) continue;
                    if (target is not Dict { Stream:null })
                        Violation("7.7.2","CatalogEntry",$"/{key} in the catalog must be a dictionary.");
                    if (Version == "2.0" && key is "StructTreeRoot" or "DPartRoot" && raw is not Reference)
                        Violation("7.7.2","CatalogIndirect",$"/{key} in the catalog requires an indirect reference.");
                    continue;
                }
                bool valid = key switch
                {
                    "Requirements" or "OutputIntents" or "Threads" or "AF" => Resolve(raw) is null or object?[],
                    "NeedsRendering" => Resolve(raw) is null or bool,
                    "Metadata" => Resolve(raw) is null or Dict { Stream:not null },
                    "OpenAction" => Resolve(raw) is null or object?[] or Dict { Stream:null },
                    "Lang" => Resolve(raw) is null or byte[],
                    _ => true
                };
                if (!valid) Violation("7.7.2","CatalogEntry",$"Invalid /{key} object type in the catalog.");
            }
            if (Resolve(Catalog.Get("Lang")) is byte[] lang && CheckedText(lang,owner:Catalog.Number) is {Length:>0} tag &&
                !PdfLanguage.Valid(tag))
                Violation("14.9.2.2","CatalogLanguage","The document language must be empty or a valid language tag.");
            if (Resolve(Catalog.Get("URI")) is Dict uri && Resolve(uri.Get("Base")) is { } location &&
                (location is not byte[] data || data.Any(b=>b>127)))
                Violation("12.6.4.7","UriBase","URI Base must be an ASCII string.");
            if (Resolve(Catalog.Get("MarkInfo")) is Dict mark)
            {
                foreach (string flag in new[] { "Marked","UserProperties","Suspects" })
                    if (Resolve(mark.Get(flag)) is not (null or bool))
                        Violation("14.7.1","MarkInfoFlag",$"Expected a boolean /{flag} in MarkInfo.");
            }
            if (Version == "2.0" && Resolve(Catalog.Get("DPartRoot")) == null && livePages.Keys.Any(p=>Resolve(p.Get("DPart"))!=null))
                Violation("14.12.3","MissingDPartRoot","A page with a DPart entry requires a catalog document part tree.");
            if (Resolve(Catalog.Get("OCProperties")) == null)
                foreach (var (number,value) in cache)
                    if (value is Dict d && d.Get("Type") is "OCG")
                    {
                        report.ObjectNumber = number;
                        Violation("7.7.2","MissingOcProperties","A document containing optional content groups requires OCProperties.");
                        break;
                    }
        }
        finally { (report.Page,report.ObjectNumber) = saved; }
    }

    void CheckPageGeometry(Dict d)
    {
        foreach (var key in new[] { "MediaBox", "CropBox", "BleedBox", "TrimBox", "ArtBox" })
            if (Resolve(d.Get(key)) is { } box &&
                (box is not object?[] rect || rect.Length != 4 || rect.Any(x => Resolve(x) is not double)))
                Violation("7.7.3", "PageRectangle", $"Expected four numeric coordinates in {key}.");
        if (Resolve(d.Get("Rotate")) is { } rotation && (!IntegerValue(rotation, int.MinValue) || (double)rotation % 90 != 0))
            Violation("7.7.3", "PageRotation", "Rotate must be a multiple of 90 degrees.");
        if (Resolve(d.Get("UserUnit")) is { } unit && (unit is not double size || size <= 0))
            Violation("7.7.3.3", "UserUnit", "UserUnit must be positive.");
    }

    readonly HashSet<Dict> checkedTemplates = [];

    // A template has no ancestors and is not one of the visible pages.
    // Named aliases must not duplicate diagnostics or consume page indices.
    void CheckTemplate(Dict page)
    {
        if (!checkedTemplates.Add(page)) return;
        var report = diagnostics!;
        var saved = (report.ObjectNumber, report.Page);
        report.ObjectNumber = page.Number ?? report.ObjectNumber;
        report.Page = null;
        try
        {
            string clause = Version == "2.0" ? "12.7.7" : "12.7.6";
            if (Resolve(page.Get("Parent")) != null)
                Violation(clause, "TemplateParent", "An invisible page template cannot have a Parent.");
            if (Resolve(page.Get("B")) != null)
                Violation(clause, "TemplateBeads", "An invisible page template cannot have article beads.");
            if (Resolve(page.Get("Resources")) is not Dict { Stream:null })
                Violation("7.7.3.3", "TemplateResources", "A template requires a local Resources dictionary.");
            if (Resolve(page.Get("MediaBox")) == null)
                Violation("7.7.3.3", "TemplateMediaBox", "A template requires a local MediaBox.");
            if (Resolve(page.Get("Contents")) is object?[] { Length:0 })
                Violation("7.7.3.3", "content.array.empty", "A template Contents array must not be empty.");
            CheckPageGeometry(page);
            CheckPageEntries(page);
            CheckAnnotations(page);
        }
        finally { (report.ObjectNumber, report.Page) = saved; }
    }

    void CheckPageEntries(Dict page)
    {
        foreach (var (key,raw) in page)
        {
            if (Version != "2.0" && key is "DPart" or "AF" or "OutputIntents") continue;
            bool valid = key switch
            {
                "Contents" => Resolve(raw) is null or Dict { Stream:not null } or object?[],
                "Thumb" or "Metadata" => Resolve(raw) is null or Dict { Stream:not null },
                "B" or "Annots" or "VP" or "OutputIntents" or "AF" => Resolve(raw) is null or object?[],
                "Dur" or "PZ" => Resolve(raw) is null or double,
                "ID" => Resolve(raw) is null or byte[],
                "StructParents" => Resolve(raw) is not { } number || IsInteger(number),
                "TemplateInstantiated" => Resolve(raw) is null or string,
                "Tabs" => Resolve(raw) is null or "R" or "C" or "S" || Version=="2.0" && Resolve(raw) is "A" or "W",
                _ => !PageMaps.Contains(key) || Resolve(raw) is null or Dict { Stream:null }
            };
            if (!valid) Violation("7.7.3.3","PageEntry",$"Unexpected /{key} value in a page object.");
        }
        if (Resolve(page.Get("Contents")) is object?[] streams)
            foreach (var item in streams)
            {
                diagnostics!.Cancellation.ThrowIfCancellationRequested();
                if (item is not Reference || Resolve(item) is not Dict { Stream:not null })
                    Violation("7.7.3.3","content.array.stream","Each page Contents array element must resolve to a stream.");
            }
        if (Resolve(page.Get("PieceInfo")) != null && Resolve(page.Get("LastModified")) == null)
            Violation("7.7.3.3","PageModified","A page with PieceInfo requires LastModified.");
        if (Resolve(page.Get("LastModified")) is { } date && !ValidDate(date))
            Violation("7.9.4","PageModifiedDate","Page LastModified must be a date.");
        if (Resolve(page.Get("VP")) is object?[] views)
            foreach (var entry in views)
            {
                diagnostics!.Cancellation.ThrowIfCancellationRequested();
                if (Resolve(entry) is not Dict { Stream:null })
                    Violation("7.7.3.3","ViewportEntry","Each VP entry must be a viewport dictionary.");
            }
    }

    void CheckDirectoryValue(string tree, byte[] key, object? value)
    {
        if (tree is not ("AP" or "Pages" or "Templates" or "IDS" or "URLS" or "EmbeddedFiles" or
            "Renditions" or "AlternatePresentations" or "JavaScript" or "Dests")) return;
        object? target = Resolve(value);
        bool valid = tree switch
        {
            "AP" => target is Dict { Stream:not null },
            "Pages" => target is Dict page && livePages.ContainsKey(page),
            "Templates" => target is Dict { Stream:null } template && !livePages.ContainsKey(template) &&
                Name(template.Get("Type")) == "Template",
            "Dests" => target is Dict { Stream:null } or object?[],
            "IDS" or "URLS" => target is Dict { Stream:null } or object?[] {Length:>0},
            "JavaScript" => target is Dict { Stream:null } action && Name(action.Get("S")) == "JavaScript",
            _ => target is Dict { Stream:null }
        };
        if (!valid)
            Violation("7.7.4","NameTreeTarget",$"Unexpected value for a {tree} name tree entry.");
        if (valid && tree == "AP" && !ValidAppearanceForm((Dict)target!))
            Violation("12.5.5","annotation.appearanceForm","The AP name tree must refer to form appearance streams.");
        if (valid && tree == "Templates") CheckTemplate((Dict)target!);
        if (tree == "Renditions")
        {
            if (key is not [254,255,..])
                Violation("7.7.4","RenditionKey","Renditions requires UTF-16BE keys with a signature.");
            else CheckedText(key);
        }
        if (Version == "2.0" && tree == "EmbeddedFiles" && target is Dict d)
        {
            var ef = Dictionary(d.Get("EF"));
            if (Resolve(ef?.Get("F")) is not Dict { Stream:not null } &&
                Resolve(ef?.Get("UF")) is not Dict { Stream:not null })
                Violation("7.7.4","EmbeddedFileEntry","Expected an embedded file stream in EF/F or EF/UF.");
        }
    }
}
