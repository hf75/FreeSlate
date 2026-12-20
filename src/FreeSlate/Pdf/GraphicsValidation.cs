namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Both spellings occur in 1.7 Table 88. Neither payload is a PDF form program.
    internal bool PostScriptObject(Dict d) => Name(d.Get("Subtype")) is "PS" ||
        Name(d.Get("Subtype")) is "Form" && Name(d.Get("Subtype2")) is "PS";

    internal void HairlineAdvice(int? owner) =>
        diagnostics?.Advise("DeviceHairline", "A zero line width depends on the output device resolution.", owner, "8.4.3.2");

    readonly HashSet<Dict> checkedShadings = [];
    internal bool BeginShadingCheck(Dict d) => checkedShadings.Add(d);
    readonly HashSet<Dict> checkedMasks = [];
    PdfFunctions? validationFunctions;

    internal bool FunctionMatches(Dict definition, int inputs, int outputs)
    {
        try { return (validationFunctions ??= new(this)).HasDimensions(definition, inputs, outputs); }
        catch (InvalidDataException ex) when (!ex.Message.Contains("limit", StringComparison.OrdinalIgnoreCase) &&
            !ex.Message.Contains("budget", StringComparison.OrdinalIgnoreCase)) { return false; }
    }

    // Validate even an unused mask without replaying its graphics program.
    // A caller checks context-dependent colour mappings at each invocation.
    internal void CheckMaskDefinition(object entry, int? owner)
    {
        if (entry is "None") return;
        void Error(string key, string reason) => ContentViolation("11.6.5", "smask." + key, reason, owner);
        if (entry is not Dict { Stream: null } mask)
        {
            Error("dictionary", "SMask must be None or a soft-mask dictionary.");
            return;
        }
        if (!checkedMasks.Add(mask)) return;
        owner = mask.Number ?? owner;
        if (Resolve(mask.Get("Type")) is not (null or "Mask"))
            Error("type", "A soft-mask Type, when present, must be Mask.");
        if (Resolve(mask.Get("S")) is not ("Luminosity" or "Alpha"))
            Error("subtype", "A soft-mask subtype must be Luminosity or Alpha.");
        if (Resolve(mask.Get("TR")) is { } transfer && transfer is not "Identity" &&
            (transfer is not Dict fn || !FunctionMatches(fn, 1, 1)))
            Error("transfer", "TR must be Identity or a single-input, single-output function.");
        if (Dictionary(mask.Get("G")) is not { Stream: not null } form || Name(form.Get("Subtype")) != "Form" ||
            Name(Dictionary(form.Get("Group"))?.Get("S")) != "Transparency")
            Error("group", "A soft mask requires a transparency group form XObject.");
    }

    // 8.4.5, 8.7.3 and 8.7.4. Check definitions separately from painting.
    // Reused and unused names are checked once, including inline dictionaries.
    internal void CheckGraphicsResources(PdfPage? page, CancellationToken token)
    {
        var report = diagnostics!;
        var visited = new HashSet<(string, Dict)>();
        var layers = new OptionalContentChecks(this, token);
        var proxies = new OpiChecks(this,token);
        var programs = new PostScriptAudit(this,report,token);
        var fonts = new FontChecks(this, token);
        var inlineResources = new Queue<Dict>();
        var descriptors = new List<Dict>();
        Interpreter? interpreter = null;
        try { layers.Catalog(); }
        catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
        int budget = 2_000_000;
        void Charge(int count = 1)
        {
            token.ThrowIfCancellationRequested();
            if ((budget -= count) < 0) throw new InvalidDataException("PDF graphics definition validation limit.");
        }
        HashSet<Dict> markForms=[], markColors=[], artworkColors=[];
        void ChargeMark() => Charge();
        foreach (var (leaf,number) in livePages)
        {
            if (leaf.Get("Annots")==null) continue;
            report.Page=number;
            try
            {
                foreach (var raw in Array(leaf.Get("Annots")))
                {
                    Charge();
                    if (Dictionary(raw) is not { Stream:null } annotation) continue;
                    report.ObjectNumber=annotation.Number ?? leaf.Number;
                    if (annotation.Get("OC")!=null) layers.External(annotation,annotation:true);
                    string kind=Name(annotation.Get("Subtype"));
                    if (Version=="2.0" && kind=="3D" && page!=null && Dictionary(annotation.Get("3DD")) is { } source)
                    {
                        var model=source.Stream!=null ? source : Dictionary(source.Get("3DD"));
                        if (model is {Stream:not null} && artworkColors.Add(model) &&
                            Resolve(model.Get("ColorSpace")) is object?[] definition)
                        {
                            report.ObjectNumber=model.Number ?? report.ObjectNumber;
                            interpreter ??= new Interpreter(this, [], new LayerVisibility(), page, _ => null);
                            interpreter.CheckArtworkSpace(definition);
                        }
                    }
                    if (kind!="PrinterMark") continue;
                    if (page!=null) interpreter ??= new Interpreter(this, [], new LayerVisibility(), page, _ => null);
                    foreach (var (_,_,program) in MarkForms(annotation,ChargeMark,markForms))
                    {
                        report.ObjectNumber=program.Number ?? annotation.Number ?? leaf.Number;
                        CheckMarkForm(program,interpreter,ChargeMark,markColors);
                    }
                }
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.Page=report.ObjectNumber=null; }
            if (budget<0) return;
        }
        foreach (var (id, location) in index)
        {
            token.ThrowIfCancellationRequested();
            if (location.Offset < 0 || cache.GetValueOrDefault(id) is not Dict d) continue;
            report.ObjectNumber = id;
            try
            {
                if (d.Get("Type") != null)
                {
                    string type = Name(d.Get("Type"));
                    if (type == "Pattern") Pattern(d);
                    if (type == "ExtGState") State(d);
                    if (type == "OCG") layers.Group(d);
                    if (type == "OCMD") layers.Membership(d);
                    if (type == "XObject") External(d);
                    if (type == "Font") fonts.Check(d);
                    if (type == "FontDescriptor") descriptors.Add(d);
                }
                if (d.Stream != null && Name(d.Get("Subtype")) is "Form" or "Image" or "PS") External(d);
                if (d.Stream != null && Num(d.Get("PatternType")) == 1) Pattern(d);
                if (d.Get("OC") != null && Dictionary(d.Get("OC")) is { } oc && Name(oc.Get("Type")) == "OCMD")
                    layers.Membership(oc);
                if (d.Get("Resources") == null || !(Name(d.Get("Type")) is "Page" or "Pages" ||
                    Name(d.Get("Subtype")) is "Form" or "Type3" || Num(d.Get("PatternType")) == 1)) continue;
                if (Dictionary(d.Get("Resources")) is not { Stream: null } resources) continue;
                ResourceMap(resources);
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.ObjectNumber = null; }
            if (budget < 0) break;
        }

        foreach (var template in checkedTemplates)
        {
            if (budget<0) break;
            report.ObjectNumber = template.Number;
            try
            {
                Charge();
                if (Dictionary(template.Get("Resources")) is { Stream:null } local)
                    ResourceMap(local);
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.ObjectNumber = null; }
        }

        // A direct Type 3 font has no entry in the object index. Its own
        // Font and XObject maps are nevertheless a distinct program scope.
        // A queue avoids recursion through nested inline font dictionaries.
        void CheckFont(Dict font)
        {
            if (font.Number==null && Name(font.Get("Subtype"))=="Type3" &&
                Dictionary(font.Get("Resources")) is { Stream:null } local &&
                visited.Add(("InlineFontResources",local))) inlineResources.Enqueue(local);
            fonts.Check(font);
        }

        // A 2.0 CharProc may have its own untyped stream dictionary
        // (erratum 128). Check its declared resources including unused slots.
        // Discovering an additional face can extend glyphDefinitions.
        for (int i=0; budget>=0 && (inlineResources.Count!=0 || Version=="2.0" && i<glyphDefinitions.Count);)
        {
            token.ThrowIfCancellationRequested();
            try
            {
                Charge();
                if (inlineResources.TryDequeue(out var resources))
                {
                    report.ObjectNumber=resources.Number;
                    ResourceMap(resources);
                    continue;
                }
                var stream=glyphDefinitions[i++].Stream;
                report.ObjectNumber=stream.Number;
                if (Dictionary(stream.Get("Resources")) is { Stream:null } local)
                    ResourceMap(local);
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.ObjectNumber=null; }
        }

        foreach (var descriptor in descriptors)
        {
            token.ThrowIfCancellationRequested();
            report.ObjectNumber = descriptor.Number;
            try { fonts.Standalone(descriptor); }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.ObjectNumber = null; }
        }

        void ResourceMap(Dict resources)
        {
            Category(resources, "ExtGState");
            Category(resources, "ColorSpace");
            Category(resources, "Pattern");
            Category(resources, "Shading");
            Category(resources, "XObject");
            programs.Inspect(resources);
            Category(resources, "Font");
            Category(resources, "Properties");
        }

        void Category(Dict resources, string kind)
        {
            if (Resolve(resources.Get(kind)) is not { } entry) return;
            if (entry is not Dict { Stream: null } group)
            {
                ContentViolation("7.8.3", "graphics.category", $"Expected a /{kind} name dictionary.", resources.Number);
                return;
            }
            if (!visited.Add((kind + "Map", group))) return;
            foreach (var (key, value) in group)
            {
                Charge();
                if (Resolve(value) is not { } item) continue;
                if (kind == "Properties")
                {
                    if (item is not Dict { Stream:null } property)
                        ContentViolation("7.8.3", "graphics.resource",
                            "A named property list must be a non-stream dictionary.",(item as Dict)?.Number ?? group.Number);
                    else if (Name(property.Get("Type")) == "OCMD") layers.Membership(property);
                    else if (Name(property.Get("Type")) == "OCG") layers.Group(property);
                    continue;
                }
                if (kind == "ColorSpace")
                {
                    if (page == null) continue;
                    interpreter ??= new Interpreter(this, [], new LayerVisibility(), page, _ => null);
                    int? saved = report.ObjectNumber;
                    try
                    {
                        report.ObjectNumber = value is Reference r ? r.Id : group.Number ?? saved;
                        interpreter.CheckResourceColor(key, item);
                    }
                    catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
                    finally { report.ObjectNumber = saved; }
                    continue;
                }
                if (item is not Dict d)
                    ContentViolation("7.8.3", "graphics.resource", $"Expected a /{kind} resource dictionary.", group.Number);
                else if (kind == "ExtGState") State(d);
                else if (kind == "XObject") { programs.Note(group,d); External(d); }
                else if (kind == "Font")
                {
                    CheckSelectableFont(d);
                    if (Version == "1.0" && Resolve(d.Get("Name")) is string name &&
                        name != key && Resolve(group.Get(name)) != d)
                        ContentViolation(Name(d.Get("Subtype")) == "Type3" ? "9.6.5" : "9.6.2.1",
                            "font.binding","Font Name does not identify this object in its resource dictionary.",d.Number);
                    CheckFont(d);
                }
                else if (kind == "Shading") Shading(d);
                else Pattern(d);
            }
        }

        void Shading(Dict d)
        {
            if (page == null) return;
            interpreter ??= new Interpreter(this, [], new LayerVisibility(), page, _ => null);
            int? saved = report.ObjectNumber;
            try
            {
                report.ObjectNumber = d.Number ?? saved;
                interpreter.CheckShading(d, (int)Num(d.Get("ShadingType")));
            }
            finally { report.ObjectNumber = saved; }
        }

        void External(Dict d)
        {
            if (!visited.Add(("XObject", d))) return;
            Charge();
            if (d.Stream == null || Resolve(d.Get("Type")) is not (null or "XObject") ||
                Resolve(d.Get("Subtype")) is not ("Form" or "Image" or "PS"))
                ContentViolation("8.8.1", "xobject.definition", "Expected an XObject stream with a supported subtype.", d.Number);
            if (Resolve(d.Get("OPI")) is { } opi && Resolve(d.Get("ImageMask")) is not true)
                proxies.Check(d,opi);
            if (PostScriptObject(d))
            {
                if (Version == "2.0")
                    ContentViolation("8.8.1", "xobject.postscript", "PDF 2.0 defines only image and form XObjects.", d.Number);
                else if (Resolve(d.Get("Level1")) is { } level && level is not Dict { Stream: not null })
                    ContentViolation("8.8.2", "xobject.level1", "Level1 requires a PostScript stream.", d.Number);
                return;
            }

            layers.External(d);
            if (Name(d.Get("Subtype")) == "Image" && Resolve(d.Get("Alternates")) is object?[] variants)
            {
                Charge(variants.Length);
                foreach (var raw in variants)
                    if (Dictionary(raw) is { Stream:null } entry) layers.External(entry);
            }
            // 8.6.3-4. Outside a content stream, an image colour space
            // must be a self-contained definition, even when never painted.
            if (page != null && Name(d.Get("Subtype")) == "Image" && Resolve(d.Get("ColorSpace")) is { } space)
            {
                interpreter ??= new Interpreter(this, [], new LayerVisibility(), page, _ => null);
                int? saved = report.ObjectNumber;
                try
                {
                    report.ObjectNumber = d.Number ?? saved;
                    interpreter.CheckResourceColor("Image",space);
                }
                finally { report.ObjectNumber = saved; }
            }
            if (Name(d.Get("Subtype")) != "Form" || Resolve(d.Get("Ref")) is not { } target) return;
            if (target is not Dict { Stream: null } reference)
            {
                ContentViolation("8.10.4.1", "xobject.ref", "Ref requires a reference dictionary.", d.Number);
                return;
            }
            int? owner = reference.Number ?? d.Number;
            var file = Resolve(reference.Get("F"));
            if (file is Dict { Stream: null } spec) NoteFileSpec(spec, owner);
            else if (file is not byte[])
                ContentViolation("8.10.4.1", "xobject.file", "A reference requires a file specification.", owner);
            var index = Resolve(reference.Get("Page"));
            if (index is byte[] label) CheckedText(label, owner: owner);
            else if (!IntegerValue(index))
                ContentViolation("8.10.4.1", "xobject.page", "Expected a non-negative page index or text label.", owner);
            if (Resolve(reference.Get("ID")) is { } ids && (ids is not object?[] pair || pair.Length != 2 ||
                Resolve(pair[0]) is not byte[] || Resolve(pair[1]) is not byte[]))
                ContentViolation("8.10.4.1", "xobject.id", "ID requires two byte strings.", owner);
        }

        bool Numbers(object? value, int size) =>
            value is object?[] items && items.Length == size && items.All(x => Resolve(x) is double);

        bool Dash(object? value)
        {
            if (value is not object?[] items || items.Length != 2 || Resolve(items[1]) is not double phase ||
                Resolve(items[0]) is not object?[] lengths) return false;
            Charge(lengths.Length);
            bool positive = false;
            foreach (var entry in lengths)
            {
                if (Resolve(entry) is not double n || n < 0) return false;
                positive |= n > 0;
            }
            return positive || lengths.Length == 0 && (Version != "2.0" || phase == 0);
        }

        void State(Dict d)
        {
            if (!visited.Add(("ExtGState", d))) return;
            Charge();
            void Error(string key, string reason, string clause = "8.4.5") =>
                ContentViolation(clause, "graphics." + key, reason, d.Number);
            object? Get(string key) => Resolve(d.Get(key));
            if (d.Stream != null || Get("Type") is not (null or "ExtGState"))
                Error("type", "Expected a graphics state dictionary with optional Type ExtGState.");
            var lw = Get("LW");
            if (lw != null && (lw is not double width || width < 0))
                Error("width", "LW must be a non-negative number.", "8.4.3.2");
            else if (lw is 0.0) HairlineAdvice(d.Number);
            bool Style(string key, int max) => Get(key) is not { } v || IsInteger(v) && (double)v >= 0 && (double)v <= max;
            if (!Style("LC", 2) || !Style("LJ", 2))
                Error("style", "LC and LJ must be integers 0, 1 or 2.");
            if (Get("ML") is { } ml && (ml is not double limit || Version == "2.0" && limit < 1))
                Error("miter", "ML must be numeric and at least 1 in PDF 2.0.", "8.4.3.5");
            if (Get("D") is { } dash)
            {
                if (!Dash(dash))
                    Error("dash", "D requires a valid dash array and a numeric phase.", "8.4.3.6");
                else if (Version != "2.0" && dash is object?[] pairDash && !IsInteger(Resolve(pairDash[1])))
                    Error("dash.integer", "The phase in a graphics state D entry must be an integer before PDF 2.0.");
            }
            if (Get("UseBlackPtComp") is not (null or "ON" or "OFF" or "Default"))
                ContentViolation("8.6.5.9", "color.bpc", "UseBlackPtComp must be the name ON, OFF or Default.", d.Number);
            if (Get("RI") is not (null or string)) Error("intent", "RI requires a name.");
            if (Get("OP") is not (null or bool) || Get("op") is not (null or bool) || !Style("OPM", 1))
                Error("overprint", "OP and op must be booleans. OPM must be 0 or 1.");
            if (Get("Font") is { } font)
            {
                if (font is not object?[] pair || pair.Length != 2 || pair[0] is not Reference ||
                    Resolve(pair[0]) is not Dict { Stream: null } face || Resolve(pair[1]) is not double)
                    Error("font", "Font requires an indirect font dictionary and a numeric size.");
                else
                {
                    CheckSelectableFont(face);
                    CheckFont(face);
                }
            }
            if (Get("FL") is { } fl && (fl is not double f || f is < 0 or > 100))
                Error("flatness", "FL must be within 0 to 100.", Version == "2.0" ? "10.7.2" : "10.6.2");
            if (Get("SM") is { } sm && (sm is not double s || s is < 0 or > 1))
                Error("smoothness", "SM must be within 0 to 1.", Version == "2.0" ? "10.7.3" : "10.6.3");
            if (Get("SA") is not (null or bool)) Error("adjustment", "SA requires a boolean.", Version == "2.0" ? "10.7.5" : "10.6.5");
            if (Get("SMask") is { } mask)
            {
                CheckMaskDefinition(mask,d.Number);
                if (page != null && mask is Dict definition &&
                    Dictionary(definition.Get("G")) is { Stream:not null } source)
                {
                    interpreter ??= new Interpreter(this,[],new LayerVisibility(),page,_ => null);
                    interpreter.CheckMaskSpace(definition,source);
                }
            }
            if (Get("AIS") is not (null or bool) || Get("TK") is not (null or bool))
                Error("transparency", "AIS and TK must be booleans.");
            if (!Alpha(Get("CA")) || !Alpha(Get("ca")))
                Error("alpha", "CA and ca require numeric alpha values between 0 and 1.", "11.6.4");
            // 11.6.3. Readers can fall back to Normal for unknown future
            // values. File conformance still requires standard mode names.
            static bool KnownMode(string name) => name == "Compatible" || Interpreter.StandardBlend(name);
            if (Get("BM") is object?[] modes)
            {
                Charge(modes.Length);
                if (modes.Any(item => Resolve(item) is not string))
                    Error("blend", "BM arrays may contain only blend mode names.", "11.6.3");
                else if (modes.Any(item => !KnownMode(Name(item))))
                    Error("blend.name", "An array contains an unknown blend mode.", "11.6.3");
            }
            else if (Get("BM") is string mode)
            {
                if (!KnownMode(mode)) Error("blend.name","Unknown blend mode.","11.6.3");
            }
            else if (Get("BM") != null)
                Error("blend", "BM requires a name or an array of names.", "11.6.3");
            if (Get("HT") is not (null or Dict or "Default")) Error("halftone", "Expected a halftone or Default.");
            if (Get("HTO") is { } origin && !Numbers(origin, 2)) Error("origin", "HTO requires a pair of numbers.");
            bool Black(object? value, bool allowDefault) => value == null || allowDefault && value is "Default" ||
                value is Dict fn && FunctionMatches(fn, 1, 1);
            if (!Black(Get("BG"), false) || !Black(Get("UCR"), false) ||
                !Black(Get("BG2"), true) || !Black(Get("UCR2"), true))
                Error("black", "Black generation and undercolour removal require scalar functions or Default for BG2 and UCR2.");
            if (!Transfer(Get("TR"), false,d.Number) || !Transfer(Get("TR2"), true,d.Number))
                Error("transfer", "Expected a scalar transfer function, Identity, four component functions, or Default for TR2.",
                    Version == "2.0" ? "10.5" : "10.4");
        }

        static bool Alpha(object? value) => value == null || value is double d && d is >= 0 and <= 1;

        bool Transfer(object? value, bool allowDefault,int? owner)
        {
            bool Component(object? v) => v is "Identity" || v is Dict fn && DeviceTransfer(fn,owner,token);
            if (value == null || Component(value) || allowDefault && value is "Default") return true;
            return value is object?[] list && list.Length == 4 && list.All(x => Component(Resolve(x)));
        }

        void Pattern(Dict d)
        {
            if (!visited.Add(("Pattern", d))) return;
            Charge();
            object? Get(string key) => Resolve(d.Get(key));
            void Error(string key, string reason, string clause = "8.7.3.1") =>
                ContentViolation(clause, "pattern." + key, reason, d.Number);
            if (Get("Type") is not (null or "Pattern") || Get("PatternType") is not (1.0 or 2.0) ||
                !IsInteger(Get("PatternType")))
                Error("type", "Expected PatternType 1 or 2 and optional Type Pattern.", "8.7.2");
            if (Get("Matrix") is { } m && !Numbers(m, 6))
                Error("matrix", "A pattern matrix requires six numbers.", "8.7.2");
            if (Get("PatternType") is 1.0)
            {
                if (d.Stream == null) Error("stream", "A tiling pattern must be a stream.");
                if (Get("PaintType") is not (1.0 or 2.0) || !IsInteger(Get("PaintType"))) Error("paint", "PaintType must be integer 1 or 2.");
                if (Get("TilingType") is not (1.0 or 2.0 or 3.0) || !IsInteger(Get("TilingType"))) Error("tiling", "TilingType must be integer 1, 2 or 3.");
                if (!Numbers(Get("BBox"), 4)) Error("bbox", "A tiling pattern requires a BBox of four numbers.");
                if (Get("XStep") is not double x || x == 0 || Get("YStep") is not double y || y == 0)
                    Error("step", "XStep and YStep must be nonzero numbers.");
                if (Get("Resources") is not Dict { Stream: null })
                    Error("resources", "A tiling pattern requires a Resources dictionary.");
            }
            if (Get("PatternType") is 2.0)
            {
                if (d.Stream != null || Get("Shading") is not Dict)
                    Error("shading", "Expected a shading pattern dictionary with a Shading entry.", "8.7.4.2");
                else Shading((Dict)Get("Shading")!);
                if (Get("ExtGState") is Dict state) State(state);
                else if (Get("ExtGState") != null)
                    Error("state", "ExtGState must be a graphics state dictionary.", "8.7.4.2");
            }
        }
    }
}
