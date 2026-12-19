namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // ISO 32000, 7.5.6, 7.7 and 7.12. Version is the highest of the
    // header and catalog versions. Inspect known dictionary roles, not
    // arbitrary occurrences of names in private data or obsolete objects.
    internal void CheckEditions(CancellationToken token)
    {
        if (!IsVersion(Version)) return;
        var report = diagnostics!;
        var saved = (report.Page, report.ObjectNumber);
        try
        {
            report.ObjectNumber = Catalog.Number;
            bool declared = Version=="1.7" && Catalog.Get("Extensions") is Dict declarations &&
                declarations.Get("ADBE") is Dict { Stream:null } adobe &&
                adobe.Get("BaseVersion") is "1.7" && IntegerValue(adobe.Get("ExtensionLevel"),3);
            int budget = 1_000_000;
            if (Catalog.Get("Extensions") is { } raw) CheckExtensionDeclarations(raw,token,ref budget);
            if (Version == "2.0" && Resolve(Catalog.Get("Requirements")) is object?[] requirements)
            {
                var visited = new HashSet<Dict>();
                foreach (var entry in requirements)
                {
                    token.ThrowIfCancellationRequested();
                    if (--budget < 0) throw new InvalidDataException("PDF requirement extension limit.");
                    if (Dictionary(entry) is not { Stream:null } item ||
                        Resolve(item.Get("V")) is not Dict ext || !visited.Add(ext)) continue;
                    report.ObjectNumber = item.Number ?? Catalog.Number;
                    CheckExtensionDeclarations(item.Get("V")!,token,ref budget,requirement:true);
                }
                report.ObjectNumber = Catalog.Number;
            }
            var check = new EditionChecks(this, report, token, declared);
            if (Version != "2.0") check.Check();
            check.CheckLinkedFeatures();
        }
        finally { (report.Page, report.ObjectNumber) = saved; }
    }

    void CheckExtensionDeclarations(object raw,CancellationToken token,ref int remaining,bool requirement=false)
    {
        int budget = remaining;
        bool Direct(object? value)
        {
            token.ThrowIfCancellationRequested();
            if (--budget < 0) throw new InvalidDataException("PDF extension declaration limit.");
            return value switch
            {
                Reference => false,
                Dict entries => entries.Values.All(Direct),
                object?[] items => items.All(Direct),
                _ => true
            };
        }

        if (!Direct(raw))
            Violation("7.12.1", "IndirectExtension", "Extensions and all nested entries must be direct objects.");
        remaining = budget;
        if (raw is not Dict { Stream: null } extensions)
        {
            if (raw is not Reference)
                Violation("7.12.1", "ExtensionDictionary", "Expected an Extensions dictionary.");
            return;
        }
        bool modern = Version == "2.0";
        string container = modern ? "7.12.2" : "7.12.1";
        if (extensions.Get("Type") is { } type && type is not "Extensions")
            Violation(container, "ExtensionType", "Expected /Type /Extensions.");
        if (!extensions.Keys.Any(k => k != "Type"))
            Violation("7.12.1", "EmptyExtensions", "Expected at least one developer extension.");

        string clause = modern ? "7.12.3" : "7.12.2";
        var urls=new Dictionary<string,(string Prefix,string? Base,string Level)>(StringComparer.Ordinal);
        // Keep private extension data out of public diagnostics. Array order
        // does not imply publication order, even within a single BaseVersion.
        void CheckOwner(Dict owner)
        {
            if (modern && (owner.Get("Metadata")!=null || owner.Get("AF")!=null))
                Violation("7.12.1","ExtensionAttachment",
                    "An extension declaration cannot contain metadata streams or associated files.");
        }
        CheckOwner(extensions);
        foreach (var (prefix, entry) in extensions)
        {
            token.ThrowIfCancellationRequested();
            if (prefix == "Type") continue;
            // The lexer preserves a decoded name as one char per byte.
            if (prefix.Length != 4)
                Violation(container, "ExtensionPrefix", "Expected a four-byte developer prefix (Annex E).");
            if (entry is object?[] items)
            {
                if (!modern)
                    Violation(clause, "ExtensionArrayVersion", "PDF 1.7 requires a single dictionary per developer prefix.");
                if (items.Length == 0)
                    Violation(clause, "EmptyExtensionArray", "No developer extension was supplied for this prefix.");
                foreach (var item in items) Developer(item, prefix, true);
            }
            else Developer(entry, prefix, false);
        }

        void Developer(object? item, string prefix, bool array)
        {
            token.ThrowIfCancellationRequested();
            if (item is not Dict { Stream: null } d)
            {
                if (item is not Reference)
                    Violation(clause, "DeveloperDictionary", "Expected a developer extension dictionary.");
                return;
            }
            CheckOwner(d);
            if (d.Get("Type") is { } t && t is not "DeveloperExtensions")
                Violation(clause, "DeveloperType", "Expected /Type /DeveloperExtensions.");
            // 1.7 compares with both declarations. PDF 2.0 correction 399
            // uses the effective version, including a catalog upgrade.
            if (d.Get("BaseVersion") is not string basis || !IsVersion(basis) || string.CompareOrdinal(basis, Version) > 0 ||
                !modern && (string.CompareOrdinal(basis, diagnostics!.Header) > 0 ||
                    Resolve(Catalog.Get("Version")) is string version && IsVersion(version) && string.CompareOrdinal(basis, version) > 0))
                Violation(modern ? "7.12.4" : "7.12.3", "ExtensionBaseVersion",
                    modern ? "Expected a PDF version name no later than the effective document version." :
                        "The extension base must not exceed the header or a declared catalog version.");
            if (!IsInteger(d.Get("ExtensionLevel")))
                Violation(modern ? "7.12.5" : "7.12.4", "ExtensionLevel", "Expected an integer ExtensionLevel.");
            // ISO 32000-2:2020 Table 49 as corrected by issue 732. Do not fetch URLs.
            if (modern && (d.Get("URL") is not byte[] url || !IsFileUrl(url)))
                Violation("7.12.6", "ExtensionUrl", "PDF 2.0 requires a documentation URL with valid URL encoding.");
            else if (modern && d.Get("URL") is byte[] valid && IsInteger(d.Get("ExtensionLevel")))
            {
                var identity=(prefix,d.Get("BaseVersion") as string,
                    ExactValue(d.Get("ExtensionLevel")!).ToString(System.Globalization.CultureInfo.InvariantCulture));
                string key=System.Text.Encoding.ASCII.GetString(valid);
                if (!urls.TryAdd(key,identity) && urls[key]!=identity)
                    diagnostics!.Advise("SharedExtensionUrl",
                        "Use a separate documentation URL for each developer extension.",clause:"7.12.3");
            }
            if (modern && d.Get("ExtensionRevision") is not (null or byte[]))
                Violation(clause, "ExtensionRevision", "ExtensionRevision must be a text string.");
            if (modern && d.Get("ExtensionRevision") is byte[] revision) CheckedText(revision);
            if (requirement) return;
            // The declaration alone never establishes implementation of an
            // extension. V=6 additionally runs the 32003 checks in Security.
            if (prefix == "ISO_" && d.Get("ExtensionLevel") is double level &&
                level is 32001 or 32002 && checkedSignatureExtensions.Contains((int)level) &&
                PdfDocument.ExtensionInfo(this, prefix, array, d).MatchesKnownDeclaration == true) return;
            if (prefix == "ISO_" && security?.UsesGcm == true && d.Get("ExtensionLevel") is 32003.0 &&
                PdfDocument.ExtensionInfo(this, prefix, array, d).MatchesKnownDeclaration == true) return;
            if (prefix == "ISO_" && DocumentIntegrity != null && d.Get("ExtensionLevel") is 32004.0 &&
                PdfDocument.ExtensionInfo(this, prefix, array, d).MatchesKnownDeclaration == true) return;
            diagnostics!.Add(clause, "UnverifiedExtension",
                "Extension use could not be verified from the declarations and observed operations.", "Limitation");
        }
    }

    // Selected unconditional version thresholds from the standard's dictionary
    // tables, cross-checked against catalog/format/pdf/objects.tsv. An extension
    // or a separately standardized profile can introduce a feature earlier.
    sealed partial class EditionChecks(PdfFile file, PdfDiagnostics report, CancellationToken token, bool declared)
    {
        readonly HashSet<Dict> resources = [], streams = [], annotations = [], actions = [], triggers = [];
        readonly HashSet<(string, Dict)> categories = [];
        int page, budget = 2_000_000;

        void Charge()
        {
            token.ThrowIfCancellationRequested();
            if (--budget < 0) throw new InvalidDataException("PDF version check limit.");
        }

        void Require(Dict owner, string feature, string clause, string earliest, bool profile = false)
        {
            if (string.CompareOrdinal(file.Version, earliest) >= 0) return;
            if (!notified.Add((owner,feature))) return;
            // An unrelated declaration cannot make every later feature
            // applicable in an earlier edition. Adobe extension level 3
            // is considered only for its own keys and selectors.
            bool conditional = profile || declared && earliest=="2.0" && feature is
                "Enforce" or "RichMedia" or "RichMediaExecute" or "Projection" or "3DU" or
                "Navigator" or "Colors" or "Folders" or "Split" or "C" or "CompressedSize" or "PRC";
            int? saved = report.ObjectNumber;
            report.ObjectNumber = owner.Number ?? saved;
            report.Add(clause, conditional ? "VersionExtension" : "FeatureVersion",
                $"/{feature} was introduced in core PDF {earliest}. The effective version is {file.Version}." +
                (conditional ? " Applicability of earlier extension or profile support is unverified." : ""),
                conditional ? "Limitation" : "Error");
            report.ObjectNumber = saved;
        }

        void Keys(Dict d, string clause, string earliest, params ReadOnlySpan<string> keys)
        {
            if (string.CompareOrdinal(file.Version, earliest) >= 0) return;
            foreach (var key in keys)
                if (file.Resolve(d.Get(key)) != null) Require(d, key, clause, earliest);
        }

        public void Check()
        {
            Dict c = file.Catalog;
            Keys(c, "7.7.2", "1.1", "Dests", "Threads", "OpenAction", "URI");
            Keys(c, "7.7.2", "1.2", "Names", "ViewerPreferences", "AcroForm");
            Keys(c, "7.7.2", "1.3", "PageLabels", "StructTreeRoot", "SpiderInfo");
            Keys(c, "7.7.2", "1.4", "Version", "AA", "Metadata", "MarkInfo", "OutputIntents", "PieceInfo");
            Keys(c, "7.7.2", "1.5", "OCProperties", "Perms", "Legal");
            Keys(c, "7.7.2", "1.7", "Extensions", "Requirements", "Collection");
            if (file.Dictionary(c.Get("Collection")) is { } portfolio && file.Version != "2.0")
            {
                Keys(portfolio, "12.3.5", "2.0", "Navigator", "Colors", "Folders", "Split");
                if (file.Name(portfolio.Get("View")) == "C") Require(portfolio, "C", "12.3.5", "2.0");
                if (file.Dictionary(portfolio.Get("Schema")) is { } schema)
                    foreach (var (name, value) in schema)
                    {
                        Charge();
                        if (name != "Type" && file.Dictionary(value) is { } field &&
                            file.Name(field.Get("Subtype")) == "CompressedSize")
                            Require(field, "CompressedSize", "12.3.5", "2.0");
                    }
            }
            string layout = file.Name(c.Get("PageLayout")), mode = file.Name(c.Get("PageMode"));
            if (layout is "TwoPageLeft" or "TwoPageRight") Require(c, layout, "7.7.2", "1.5");
            if (mode == "UseOC") Require(c, mode, "7.7.2", "1.5");
            if (mode == "UseAttachments") Require(c, mode, "7.7.2", "1.6");
            if (c.Get("AF") != null) Require(c, "AF", "14.13", "2.0", profile: true);
            if (c.Get("DSS") != null) Require(c, "DSS", "12.8", "2.0", profile: true);
            if (file.trailer.Get("Type") is "XRef" || file.trailer.Get("XRefStm") != null)
                Require(file.trailer, "XRef", "7.5.8", "1.5");
            if (file.Dictionary(c.Get("ViewerPreferences")) is { } prefs)
            {
                Keys(prefs, "12.2", "1.3", "Direction");
                Keys(prefs, "12.2", "1.4", "DisplayDocTitle", "ViewArea", "ViewClip", "PrintArea", "PrintClip");
                Keys(prefs, "12.2", "1.6", "PrintScaling");
                Keys(prefs, "12.2", "1.7", "Duplex", "PickTrayByPDFSize", "PrintPageRange", "NumCopies");
                Keys(prefs, "12.2", "2.0", "Enforce");
            }
            if (file.Dictionary(c.Get("Names")) is { } names)
            {
                Keys(names, "7.7.4", "1.3", "AP", "JavaScript", "Pages", "Templates", "IDS", "URLS");
                Keys(names, "7.7.4", "1.4", "EmbeddedFiles", "AlternatePresentations");
                Keys(names, "7.7.4", "1.5", "Renditions");
            }
            if (file.Dictionary(c.Get("AcroForm")) is { } form)
            {
                Keys(form, "12.7", "1.3", "SigFlags", "CO");
                Keys(form, "12.7", "1.5", "XFA");
            }
            Action(c.Get("OpenAction"));
            AdditionalActions(c);
            foreach (var (leaf, res) in file.validatedPages) Page(leaf, res);
        }

        void Page(Dict d, Dict? res)
        {
            Charge();
            report.Page = ++page;
            report.ObjectNumber = d.Number;
            Keys(d, "7.7.3.3", "1.1", "B", "Dur", "Trans");
            Keys(d, "7.7.3.3", "1.2", "AA");
            Keys(d, "7.7.3.3", "1.3", "LastModified", "BleedBox", "TrimBox", "ArtBox", "PieceInfo", "StructParents", "ID", "PZ", "SeparationInfo");
            Keys(d, "7.7.3.3", "1.4", "BoxColorInfo", "Group", "Metadata");
            Keys(d, "7.7.3.3", "1.5", "Tabs", "TemplateInstantiated", "PresSteps");
            Keys(d, "7.7.3.3", "1.6", "UserUnit", "VP");
            Keys(d, "7.7.3.3", "2.0", "OutputIntents");
            if (d.Get("AF") != null) Require(d, "AF", "14.13", "2.0", profile: true);
            AdditionalActions(d);
            foreach (var item in file.Array(d.Get("Annots")))
            {
                Charge();
                if (file.Dictionary(item) is { } annot && annotations.Add(annot)) Annotation(annot);
            }
            if (file.Resolve(d.Get("Contents")) is object?[] parts)
            {
                foreach (var item in parts)
                {
                    Charge();
                    if (file.Dictionary(item) is { } part) Filters(part);
                }
            }
            else if (file.Dictionary(d.Get("Contents")) is { } contents) Filters(contents);
            Resources(res, 0);
        }

        void Annotation(Dict d)
        {
            var subtype = file.Name(d.Get("Subtype"));
            string? earliest = subtype switch
            {
                "Movie" or "Sound" or "Widget" => "1.2",
                "Circle" or "FileAttachment" or "FreeText" or "Highlight" or "Ink" or "Line" or "Popup" or
                    "Square" or "Stamp" or "StrikeOut" or "TrapNet" or "Underline" => "1.3",
                "PrinterMark" or "Squiggly" => "1.4",
                "Caret" or "Polygon" or "PolyLine" or "Screen" => "1.5",
                "Watermark" or "3D" => "1.6",
                "Redact" => "1.7",
                "Projection" or "RichMedia" => "2.0",
                _ => null
            };
            if (earliest != null) Require(d, subtype, "12.5.6", earliest);
            Keys(d, "12.5.2", "1.1", "M", "F", "C");
            Keys(d, "12.5.2", "1.2", "AP", "AS");
            Keys(d, "12.5.2", "1.3", "P", "StructParent");
            Keys(d, "12.5.2", "1.4", "NM");
            Keys(d, "12.5.2", "1.5", "OC");
            Keys(d, "12.5.2", "2.0", "ca", "BM", "Lang");
            // Issue 299 corrects the introduction of the Link and FreeText
            // border style entries independently of the BS object type.
            if (subtype == "Link")
            {
                Keys(d, "12.5.6.5", "1.3", "BS", "PA");
                Keys(d, "12.5.6.5", "1.6", "QuadPoints");
            }
            if (subtype == "FreeText") Keys(d, "12.5.6.6", "1.3", "BS");
            if (subtype == "3D")
            {
                Keys(d, "13.6.2", "2.0", "3DU", "GEO");
                var model=file.Dictionary(d.Get("3DD"));
                if (model is { Stream:null }) model=file.Dictionary(model.Get("3DD"));
                if (model is { Stream:not null } && file.Name(model.Get("Subtype"))=="PRC")
                    Require(model,"PRC","13.6.3.1","2.0");
            }
            if (subtype is "Link" or "Widget" or "Screen") Action(d.Get("A"));
            AdditionalActions(d);
        }

        void AdditionalActions(Dict owner)
        {
            if (file.Dictionary(owner.Get("AA")) is not { } aa || !triggers.Add(aa)) return;
            foreach (var target in aa.Values) Action(target);
        }

        // Inspect only the action type and successors, never script content,
        // file specifications, URLs or any other payload.
        void Action(object? value)
        {
            ActionWalk.Run(file,value,(d,_)=>
            {
                if (!actions.Add(d)) return false;
                Keys(d,"12.6.2","1.2","Next");
                var kind = file.Name(d.Get("S"));
                string? earliest = kind switch
                {
                    "GoTo" or "GoToR" or "Launch" or "Thread" or "URI" => "1.1",
                    "Hide" or "ImportData" or "Movie" or "Named" or "ResetForm" or "Sound" or "SubmitForm" => "1.2",
                    "JavaScript" => "1.3",
                    "Rendition" or "SetOCGState" or "Trans" => "1.5",
                    "GoToE" or "GoTo3DView" => "1.6",
                    "GoToDp" or "RichMediaExecute" => "2.0",
                    _ => null
                };
                if (earliest != null) Require(d, kind, "12.6.4", earliest);
                if (kind is "GoTo" or "GoToR") Keys(d,"12.6.4","2.0","SD");
                if (kind is "Launch" or "GoToR") Keys(d,"12.6.4","1.2","NewWindow");
                return true;
            },Charge);
        }

        void Filters(Dict d)
        {
            if (d.Stream == null || !streams.Add(d)) return;
            Inspect(file.Resolve(d.Get("Filter")));
            if (file.Resolve(d.Get("F")) != null) Inspect(file.Resolve(d.Get("FFilter")));
            void Inspect(object? filter)
            {
                if (filter is object?[] list)
                    foreach (var name in list) { Charge(); Filter(file.Name(name)); }
                else if (filter is string name) Filter(name);
            }

            void Filter(string key)
            {
                switch (key)
                {
                    case "FlateDecode": Require(d, key, "7.4.4", "1.2"); break;
                    case "JBIG2Decode": Require(d, key, "7.4.7", "1.4"); break;
                    case "JPXDecode": Require(d, key, "7.4.9", "1.5"); break;
                    case "Crypt": Require(d, key, "7.4.10", "1.5"); break;
                }
            }
        }

        void Resources(Dict? res, int depth)
        {
            if (res == null || !resources.Add(res)) return;
            if (depth > 64) throw new InvalidDataException("PDF resource version depth limit.");
            Keys(res, "7.8.3", "1.2", "ExtGState", "Pattern", "Properties");
            Keys(res, "7.8.3", "1.3", "Shading");
            foreach (var kind in new[] { "ExtGState", "XObject", "Font" })
            {
                if (file.Dictionary(res.Get(kind)) is not { } group || !categories.Add((kind, group))) continue;
                foreach (var value in group.Values)
                {
                    Charge();
                    if (file.Dictionary(value) is not { } d) continue;
                    if (kind == "ExtGState")
                    {
                        Keys(d, "8.4.5", "1.3", "LW", "LC", "LJ", "ML", "D", "RI", "op", "OPM", "Font", "BG2", "UCR2", "TR2", "FL", "SM");
                        Keys(d, "8.4.5", "1.4", "SMask", "BM", "CA", "ca", "AIS", "TK");
                        Keys(d, "8.4.5", "2.0", "UseBlackPtComp", "HTO");
                    }
                    else if (kind == "Font")
                    {
                        if (file.Name(d.Get("Subtype")) == "Type0") Require(d, "Type0", "9.7", "1.2");
                        Keys(d, "9.10", "1.2", "ToUnicode");
                    }
                    else
                    {
                        Filters(d);
                        Keys(d, "8", "1.4", "Metadata");
                        Keys(d, "8", "1.5", "OC");
                        switch (file.Name(d.Get("Subtype")))
                        {
                            case "Image":
                                Keys(d, "8.9", "1.3", "Alternates", "Mask");
                                Keys(d, "8.9", "1.4", "SMask");
                                Keys(d, "8.9", "1.5", "SMaskInData");
                                break;
                            case "Form":
                                Keys(d, "8.10", "1.4", "Group", "Ref");
                                Resources(file.Dictionary(d.Get("Resources")), depth + 1);
                                break;
                        }
                    }
                }
            }
        }
    }
}
