using FreeSlate.Html;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal void ReportUnboundResource(string category, string key, bool glyph) =>
        diagnostics?.Add(glyph ? "7.8.3" : "8.10.2", glyph ? "UnboundGlyphResource" : "UnboundFormResource",
            $"Cannot resolve inherited resources such as /{category} /{key} without an invocation.", "Limitation");

    internal static bool ValidResource(string category, object? value) => category switch
    {
        "ColorSpace" => value is string or object?[],
        "XObject" => value is Dict { Stream: not null },
        "Shading" or "Pattern" => value is Dict,
        _ => value is Dict { Stream: null }
    };

    // 8.10.2. The index includes alternate appearances and forms that no page
    // currently paints. Avoid recursive resource walks; declarations can share
    // dictionaries or refer back to a form without ever invoking it.
    internal void CheckUnusedForms(PdfPage page, Dictionary<Dict,PdfFont> fonts, CancellationToken token)
    {
        var report = diagnostics!;
        Interpreter? reader = null;
        var checkedResources = new HashSet<Dict>();
        var checkedCategories = new HashSet<(string, Dict)>();
        string[] categories = ["Font", "XObject", "ExtGState", "Shading", "Pattern", "ColorSpace", "Properties"];
        bool Numbers(object? value, int length) =>
            Resolve(value) is object?[] items && items.Length == length && items.All(x => Resolve(x) is double);

        void Resources(Dict resources)
        {
            if (!checkedResources.Add(resources)) return;
            foreach (string category in categories)
            {
                if (Resolve(resources.Get(category)) is not { } entry) continue;
                if (entry is not Dict { Stream: null } names)
                {
                    Violation("7.8.3", "content.form.category", $"/{category} must be a resource subdictionary.");
                    continue;
                }
                if (!checkedCategories.Add((category, names))) continue;
                foreach (var (key, reference) in names)
                {
                    token.ThrowIfCancellationRequested();
                    if (Resolve(reference) is { } value && !ValidResource(category, value))
                        Violation("7.8.3", "content.form.entry", $"Invalid /{category} resource /{key}.");
                }
            }
        }

        int glyphBudget = 2_000_000;
        foreach (var (stream, font, local, box) in glyphDefinitions)
        {
            token.ThrowIfCancellationRequested();
            report.ObjectNumber = stream.Number;
            try
            {
                if (!DataAvailable(stream)) continue;
                if (local != null) Resources(local);
                if (local == null && glyphContexts.TryGetValue(font,out var contexts))
                {
                    foreach (var (resources,number) in contexts)
                    {
                        token.ThrowIfCancellationRequested();
                        if (--glyphBudget < 0) throw new InvalidDataException("PDF Type 3 context limit.");
                        if (checkedGlyphs.Contains((stream,font,resources))) continue;
                        report.Page=number;
                        reader ??= new Interpreter(this, fonts, new LayerVisibility(), page, _ => null);
                        reader.CheckUnusedFormProgram(stream,resources,token,box,scope:resources);
                    }
                }
                else if (local == null || !checkedGlyphs.Contains((stream,font,local)))
                {
                    reader ??= new Interpreter(this, fonts, new LayerVisibility(), page, _ => null);
                    reader.CheckUnusedFormProgram(stream,local,token,box);
                }
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.ObjectNumber = report.Page = null; }
            if (glyphBudget < 0 || DecodeBudgetExceeded) return;
        }
        foreach (var (id, location) in index)
        {
            token.ThrowIfCancellationRequested();
            if (location.Offset < 0 || cache.GetValueOrDefault(id) is not Dict form ||
                form.Get("Subtype") == null && form.Get("PatternType") == null)
                continue;
            report.ObjectNumber = id;
            try
            {
                if (form.Stream != null && Num(form.Get("PatternType")) == 1)
                {
                    var tile = Dictionary(form.Get("Resources"));
                    if (tile is { Stream:null }) Resources(tile);
                    if (!report.Programs.Seen(id,"Pattern") && DataAvailable(form))
                    {
                        reader ??= new Interpreter(this, fonts, new LayerVisibility(), page, _ => null);
                        reader.CheckUnusedFormProgram(form,tile ?? new Dict(),token,pattern:true);
                    }
                    continue;
                }
                if (Name(form.Get("Subtype")) != "Form" || PostScriptObject(form)) continue;
                var type = Resolve(form.Get("Type"));
                if (type is not (null or "XObject")) continue;
                if (form.Stream == null)
                {
                    if (type != null) Violation("8.10.2", "content.form.stream", "A form XObject must be a stream.");
                    continue;
                }
                if (Resolve(form.Get("Name")) is not (null or string) ||
                    Version == "1.0" && Resolve(form.Get("Name")) == null)
                    Violation("8.10.2", "content.form.name", "Form Name must be a name and is required in PDF 1.0.");
                if (Resolve(form.Get("Metadata")) is { } meta &&
                    (meta is not Dict { Stream:not null } packet || Name(packet.Get("Type")) != "Metadata" ||
                     Name(packet.Get("Subtype")) != "XML"))
                    Violation("14.3.2", "content.form.metadata", "Form Metadata must be an XML metadata stream.");
                var parent = Resolve(form.Get("StructParent"));
                var parents = Resolve(form.Get("StructParents"));
                if (parent != null && !IntegerValue(parent) || parents != null && !IntegerValue(parents))
                    Violation("8.10.2", "content.form.parent", "Expected a non-negative integer parent key.");
                if (parent != null && parents != null)
                    Violation("8.10.2", "structure.parentConflict", "StructParent and StructParents cannot occur together.");
                if (Resolve(form.Get("FormType")) is { } code && (code is not 1.0 || !IsInteger(code)))
                    Violation("8.10.2", "content.form.type", "FormType must be 1.");
                if (!Numbers(form.Get("BBox"), 4))
                    Violation("8.10.2", "content.form.bbox", "A form requires a BBox of four numbers.");
                if (Resolve(form.Get("Matrix")) is { } matrix && !Numbers(matrix, 6))
                    Violation("8.10.2", "content.form.matrix", "A form Matrix requires six numbers.");
                var entry = Resolve(form.Get("Resources"));
                var local = entry as Dict;
                if (local?.Stream != null) local = null;
                if (local != null) Resources(local);
                else if (entry != null || Version == "2.0")
                    Violation("8.10.2", "content.form.resources", "Expected a local form Resources dictionary.");
                if (report.Programs.SeenForm(id)) continue;
                reader ??= new Interpreter(this, fonts, new LayerVisibility(), page, _ => null);
                // Detached groups may be independent soft mask sources.
                // Do not assume the blending space of the first page.
                if (form.Get("Group") != null) reader.CheckGroup(form, local ?? new(), true);
                if (DataAvailable(form)) reader.CheckUnusedFormProgram(form,LocalProgramResources(form),token);
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.ObjectNumber = null; }
        }
    }
}

sealed partial class Interpreter
{
    // A detached program has no implicit first page and no known incoming
    // colour space or font. Propagate only values set by the program or by
    // its actual parent. Follow executed operators, not declaration cycles.
    internal void CheckUnusedFormProgram(Dict stream, Dict? local, CancellationToken token,
        double[]? glyphBox = null, bool pattern = false, Dict? scope = null)
    {
        var initial = new State(Matrix.Identity, []) { FillSpace=null, StrokeSpace=null };
        DetachedProgram(stream,local,initial,scope,token,glyphBox != null ? "Type3" : pattern ? "Pattern":"Form",glyphBox);
    }

    void DetachedProgram(Dict stream, Dict? local, State initial, Dict? scope, CancellationToken token,
        string kind, double[]? glyphBox = null)
    {
        token.ThrowIfCancellationRequested();
        if (stream.Stream == null || file.PostScriptObject(stream) || !file.DataAvailable(stream)) return;
        if (active.Contains(stream))
        {
            bool glyph = glyphBox != null || glyphDepth != 0;
            file.ContentViolation(glyph ? file.Version=="2.0" ? "9.6.4":"9.6.5" :
                kind=="Pattern" ? "8.7.3.1":"8.10.2", glyph ? "content.glyph.recursion":"content.form.recursion",
                "Recursive content program invocation.",stream.Number);
            return;
        }
        if (active.Count >= 32) throw new InvalidDataException("PDF detached program nesting limit.");
        var report = file.Diagnostics!;
        var saved = (report.ObjectNumber,colorResources);
        active.Add(stream);
        if (glyphBox != null) glyphDepth++;
        try
        {
            report.ObjectNumber = stream.Number;
            var bytes = file.Decode(stream);
            var counts = report.Programs.Begin(kind,stream,report.Page,bytes.Length,false,false,true);
            colorResources = file.Dictionary(local?.Get("ColorSpace"));
            InspectDetached(stream,local,initial,scope,token,kind,glyphBox,bytes);
            report.Programs.Finish(counts,stream,kind);
        }
        finally
        {
            if (glyphBox != null) glyphDepth--;
            active.Remove(stream);
            (report.ObjectNumber,colorResources) = saved;
        }
    }

    void InspectDetached(Dict stream, Dict? local, State initial, Dict? scope, CancellationToken token,
        string kind, double[]? glyphBox, byte[] bytes)
    {
        var resources = local ?? new Dict();
        var validation = new ContentValidation(file,resources,stream.Number,null,glyphBox!=null,
            detached:true,inherited:local==null,glyphBox:glyphBox,tiling:kind=="Pattern");
        var state = initial with { };
        if (kind=="Pattern")
        {
            state.Stencil=file.Num(stream.Get("PaintType"))==2;
            state.GlyphStencil=false;
            state.Pattern=state.StrokePattern=null;
        }
        if (!state.Stencil) state.PatternParent=initial;
        var stack = new Stack<State>();
        var args = new List<object?>();
        int compatibility = 0;
        var lex = file.Lex(bytes);
        Dict? Find(string category,string name) => Resource(resources,category,name) as Dict;
        void Call(Dict form,State caller,string use)
        {
            var names=file.LocalProgramResources(form) ?? (use=="Pattern" ? new Dict() : scope);
            DetachedProgram(form,names,caller,scope,token,use);
        }
        void Settings(Dict? graphics)
        {
            if (graphics == null) return;
            if (file.Array(graphics.Get("Font")) is [var face, _] && file.Dictionary(face) is { } font)
                state.Font = Font(font);
            if (file.Dictionary(file.Dictionary(graphics.Get("SMask"))?.Get("G")) is { Stream:not null } group)
                Call(group,new State(Matrix.Identity,[]),"SoftMask");
        }
        void PatternCall(Dict? pattern)
        {
            if (pattern == null) return;
            if (file.Num(pattern.Get("PatternType")) == 1) Call(pattern,state.PatternParent ?? initial,"Pattern");
            else if (file.Dictionary(pattern.Get("ExtGState")) is { } parameters)
            {
                var old=state;
                state=state with { };
                Settings(parameters);
                state=old;
            }
        }
        void Paint(bool fill, bool stroke)
        {
            if (fill) PatternCall(state.Pattern);
            if (stroke) PatternCall(state.StrokePattern);
        }
        void ShowString(byte[] data)
        {
            if (state.Font?.Type3 is not { } font)
            {
                Paint((state.Mode&3) is 0 or 2,(state.Mode&3) is 1 or 2);
                return;
            }
            int at=0;
            while (at<data.Length)
            {
                if (++operations>8_000_000) throw lex.Error("PDF detached glyph limit");
                var glyph=state.Font.Next(data,ref at);
                if (font.Lookup(glyph.Procedure) is not { } proc) continue;
                var names=file.LocalProgramResources(proc.Stream,true,font.Resources) ?? scope;
                DetachedProgram(proc.Stream,names,state,scope,token,"Type3",font.FontBounds);
            }
        }
        void SetSpace(bool stroke,object? space)
        {
            if (stroke) { state.StrokeSpace=space; state.StrokePattern=null; }
            else { state.FillSpace=space; state.Pattern=null; }
        }

        while (true)
        {
            lex.Skip();
            if (lex.Peek < 0) break;
            if (++tokens > 32_000_000 || args.Count > 65536) throw lex.Error("Form operation limit");
            if ((tokens & 4095) == 0) token.ThrowIfCancellationRequested();
            int at = lex.Position;
            var operand = lex.Read(false);
            if (operand is not Keyword keyword)
            {
                args.Add(operand);
                continue;
            }
            if (++operations > 8_000_000) throw lex.Error("Operator limit");
            var op = keyword.Value;
            validation.Operator(op,args,state,at,compatibility,lex.HasLiteralPair);
            if (state.Stencil && op is "CS" or "cs" or "G" or "g" or "RG" or "rg" or "K" or "k"
                or "SC" or "SCN" or "sc" or "scn" or "sh" or "ri")
            {
                args.Clear();
                continue;
            }
            switch (op)
            {
                case "d1" when glyphBox != null:
                    state.GlyphStencil |= !state.Stencil;
                    state.Stencil=true;
                    break;
                case "q":
                    if (stack.Count > 1024) throw lex.Error("Graphics stack limit");
                    stack.Push(state with { });
                    break;
                case "Q": if (stack.TryPop(out var previous)) state=previous; break;
                case "BX": compatibility++; break;
                case "EX": compatibility=Math.Max(0,compatibility-1); break;
                case "BI":
                    var image=Inline(lex,resources,out bool missingSeparator);
                    validation.InlineImage(image,state,missingSeparator);
                    if (image.Get("ImageMask") is true) Paint(true,false);
                    break;
                case "Tr" when args is [double mode]: state.Mode=(int)mode; break;
                case "cs" or "CS" when args is [string key]:
                    var space = BuiltInSpace(key) ? key : Resource(resources,"ColorSpace",key);
                    if (space != null) CheckColorSpace(space);
                    SetSpace(op=="CS",space);
                    break;
                case "sh" when args is [string name] && Find("Shading",name) is { } shading:
                    CheckShading(shading,(int)file.Num(shading.Get("ShadingType")));
                    break;
                case "g" or "G": SetSpace(op=="G","DeviceGray"); break;
                case "rg" or "RG": SetSpace(op=="RG","DeviceRGB"); break;
                case "k" or "K": SetSpace(op=="K","DeviceCMYK"); break;
                case "Do" when args is [string name] && Find("XObject",name) is { } obj:
                    if (file.Name(obj.Get("Subtype"))=="Form") Call(obj,state,"Form");
                    else if (file.Resolve(obj.Get("ImageMask")) is true) Paint(true,false);
                    break;
                case "gs" when args is [string gs]: Settings(Find("ExtGState",gs)); break;
                case "Tf" when args is [string face,double]:
                    state.Font=Find("Font",face) is { } f ? Font(f) : null;
                    break;
                case "Tj" or "'" or "\"" when args.LastOrDefault() is byte[] data: ShowString(data); break;
                case "TJ" when args is [object?[] array]:
                    foreach (var piece in array) if (piece is byte[] literal) ShowString(literal);
                    break;
                case "scn" or "SCN" or "sc" or "SC":
                    var pattern=args.LastOrDefault() is string keyName ? Find("Pattern",keyName) : null;
                    if (op[0]=='s') state.Pattern=pattern;
                    else state.StrokePattern=pattern;
                    break;
                case "f" or "F" or "f*": Paint(true,false); break;
                case "S" or "s": Paint(false,true); break;
                case "B" or "B*" or "b" or "b*": Paint(true,true); break;
            }
            args.Clear();
        }
        validation.Finish(args, lex.Position);
    }
}
