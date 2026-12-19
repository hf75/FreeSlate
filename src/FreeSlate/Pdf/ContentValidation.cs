namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal void ContentViolation(string clause, string code, string message, int? number, string severity = "Error")
    {
        if (diagnostics == null) return;
        var previous = diagnostics.ObjectNumber;
        try
        {
            diagnostics.ObjectNumber = number ?? previous;
            diagnostics.Add(clause, code, message, severity);
        }
        finally { diagnostics.ObjectNumber = previous; }
    }
}

sealed partial class Interpreter
{
    static bool BuiltInSpace(string name) => name is "DeviceGray" or "DeviceRGB" or "DeviceCMYK" or "Pattern";

    int validatingHidden;

    // Inspect hidden or non-painting calls in the actual graphics state.
    // These passes do not create visible marks or contribute to extraction.
    void CheckSuppressedPatterns(State state,Dict resources,bool fill,bool stroke)
    {
        if (fill && state.Pattern is { } interior) PatternProgram(interior);
        if (stroke && state.StrokePattern is { } edge) PatternProgram(edge);

        void PatternProgram(Dict pattern)
        {
            if (file.Num(pattern.Get("PatternType")) == 2)
            {
                if (file.Dictionary(pattern.Get("ExtGState")) is { } parameters)
                {
                    var previous = (intent,blackPoint);
                    try { Extended(state with { Output=[],Backdrop=null },parameters,resources); }
                    finally { (intent,blackPoint)=previous; }
                }
                return;
            }
            if (pattern.Stream == null) return;
            var saved = lastLetterEnd;
            validatingHidden++;
            patternDepth++;
            try
            {
                var cell = (state.PatternParent ?? state) with
                    { Output=[],Backdrop=null,Pattern=null,StrokePattern=null,Mask=null,Transfer=null };
                Form(cell, pattern, resources, kind:"Pattern");
            }
            finally { lastLetterEnd=saved; patternDepth--; validatingHidden--; }
        }
    }

    void CheckSuppressedGlyph(State state,PdfType3 font,PdfFont.Letter glyph)
    {
        if (font.Lookup(glyph.Procedure) is not { } program) return;
        int saved = lastLetterEnd;
        validatingHidden++;
        try { DrawProgram(state with { Output=[], Backdrop=null },font,program,state.Ctm); }
        finally { lastLetterEnd=saved; validatingHidden--; }
    }

    // OC visibility is a viewing decision. In validation mode, check the program
    // behind a suppressed Do as well. Never attach its graphics to the page, or
    // admit any of its glyphs or replacement text to the page's reading order.
    void CheckHiddenXObject(State state, Dict obj, Dict resources)
    {
        int saved = lastLetterEnd;
        validatingHidden++;
        try
        {
            var scratch = state with { Output = [], Backdrop = null };
            if (file.Name(obj.Get("Subtype")) == "Form") Form(scratch, obj, resources);
            else if (file.Name(obj.Get("Subtype")) == "Image") Image(scratch, obj, resources);
            else file.Warnings.Add("Unsupported XObject");
        }
        finally { lastLetterEnd = saved; validatingHidden--; }
    }

    // Keep diagnostics independent of the tolerant interpreter. Each invocation gets its
    // own grammar state, including Forms, pattern cells, glyphs and annotation appearances.
    sealed partial class ContentValidation(PdfFile file, Dict resources, int? owner,
        List<(int Start, int? Number)>? spans, bool glyph, bool detached = false, bool inherited = false,
        double[]? glyphBox = null, double[]? crop = null, bool tiling = false)
    {
        readonly GlyphGeometry? bounds = glyphBox == null ? null : new GlyphGeometry(file, glyphBox);
        readonly bool pdf2 = file.Version == "2.0";
        readonly Stack<string> nesting = new();
        readonly Stack<bool> savedClipModes = new();
        MarkedProgram? marked;
        readonly HashSet<double> ids = [];
        bool inText, clippingText, path, clip, reportedInheritance, first = true;
        int offset, saves, marks, sections, stream, outerLayer;
        string op = "";

        void Error(string clause, string code, string message)
        {
            if (defaultAppearance)
            {
                AppearanceError(code);
                return;
            }
            if (pdf2 && clause == "9.6.5") clause = "9.6.4";
            int position = Location(out var number);
            file.ContentViolation(clause, "content." + code, $"At decoded byte {position} ({op}): {message}", number);
        }

        // 8.7.3.1 restricts the content of a tiling cell, including
        // coloured cells. Table 52 also includes the origin (issue 260).
        static readonly string[] DeviceSettings =
            ["OP","op","OPM","BG","BG2","UCR","UCR2","TR","TR2","HT","HTO","FL","SM"];
        static readonly string[] LegacyStencilSettings = ["TR","BG","UCR","TR2","BG2","UCR2","HT"];
        void CellDeviceSetting(string key)
        {
            string reason = $"A tiling pattern sets the device-dependent parameter {key}.";
            if (pdf2) Error("8.7.3.1", "pattern.device", reason);
            else
            {
                Location(out int? number);
                file.Diagnostics!.Advise("PatternDevice", reason,number,"8.7.3.1");
            }
        }

        // Annex A summarizes the operator tables. A compatibility section
        // explicitly allows an older reader to ignore newer instructions.
        void Observe(string op, int compatibility)
        {
            var programs = file.Diagnostics!.Programs;
            programs.Operator(op);
            if (pdf2)
            {
                if (op=="F")
                {
                    Location(out int? number);
                    programs.DeprecatedFill(number,file.Diagnostics.Page);
                }
                return;
            }
            if (compatibility > 0 || file.Version is not ("1.0" or "1.1" or "1.2")) return;
            string since = op switch
            {
                "BX" or "EX" or "CS" or "cs" or "SC" or "sc" => "1.1",
                "BDC" or "BMC" or "DP" or "EMC" or "MP" or "gs" or "SCN" or "scn" => "1.2",
                "sh" => "1.3",
                _ => "1.0"
            };
            if (string.CompareOrdinal(file.Version,since)<0)
                Error("7.8.2","operator.version",$"This operator was introduced in PDF {since}.");
        }

        // Boundaries are between lexical tokens, not necessarily between
        // instructions or composite objects. Arrays can span streams.
        int nextBoundary = 1;
        public void Token(int begin, int end)
        {
            if (spans == null) return;
            while (nextBoundary < spans.Count && spans[nextBoundary].Start <= begin) nextBoundary++;
            if (nextBoundary == spans.Count || spans[nextBoundary].Start >= end) return;
            offset=begin;
            op="token";
            Error("7.7.3.3","array.token","A string or inline data token crosses a Contents stream boundary.");
        }

        int Location(out int? number)
        {
            number=owner;
            if (spans is not { Count:>0 }) return offset;
            while (stream+1<spans.Count && spans[stream+1].Start<=offset) stream++;
            number=spans[stream].Number;
            return offset-spans[stream].Start;
        }

        // 7.8.2, 8.2, Tables 50/51 and the operator tables they reference.
        // # number, N name, S byte string, A array, P property list or its resource name.
        // ID and EI are consumed by the inline-image parser after BI.
        internal static string? Signature(string op) => op switch
        {
            "q" or "Q" or "h" or "W" or "W*" or "S" or "s" or "f" or "F" or "f*" or "B" or "B*" or
                "b" or "b*" or "n" or "BT" or "ET" or "T*" or "BI" or "EMC" or "BX" or "EX" => "",
            "w" or "J" or "j" or "M" or "i" or "Tc" or "Tw" or "Tz" or "TL" or "Tr" or "Ts" or "G" or "g" => "#",
            "m" or "l" or "Td" or "TD" or "d0" => "##",
            "rg" or "RG" => "###",
            "v" or "y" or "re" or "K" or "k" => "####",
            "cm" or "c" or "Tm" or "d1" => "######",
            "gs" or "ri" or "CS" or "cs" or "sh" or "Do" or "BMC" or "MP" => "N",
            "d" => "A#",
            "Tf" => "N#",
            "Tj" or "'" => "S",
            "\"" => "##S",
            "TJ" => "A",
            "BDC" or "DP" => "NP",
            "SC" or "SCN" or "sc" or "scn" => "*",
            _ => null
        };

        // 8.2 recommends changing a parameter only when necessary. Compare
        // adjacent absolute settings within one program. A transform, show,
        // save/restore or resource application can carry its own side effects.
        string? lastSetting;
        readonly double[] latestValues=new double[4];

        void RepeatingSetting(string? previous,List<object?> args)
        {
            if (defaultAppearance || op is not ("w" or "J" or "j" or "M" or "i" or "Tc" or "Tw" or
                "Tz" or "TL" or "Tr" or "Ts" or "G" or "g" or "rg" or "RG" or "K" or "k")) return;
            bool same=previous==op;
            for (int i=0;i<args.Count;i++)
            {
                double n=(double)args[i]!;
                if (Math.Abs(n)>=9007199254740992d) return;
                same &= latestValues[i]==n;
                latestValues[i]=n;
            }
            lastSetting=op;
            if (!same) return;
            Location(out int? number);
            file.Diagnostics!.Advise("RepeatedGraphicsParameter",
                "Consecutive graphics state instructions set the same value.",number,"8.2");
        }

        public void Operator(string name, List<object?> args, State state, int at, int compatibility,
            bool literalPair = false, StructureScope scope=default)
        {
            var previous=lastSetting;
            lastSetting=null;
            offset = at;
            op = name;
            if (glyph && first && op is not ("d0" or "d1"))
                Error("9.6.5", "glyph.declaration", "A Type 3 glyph must start with d0 or d1.");
            if (op is "d0" or "d1" && (!glyph || !first))
                Error("9.6.5", "glyph.context", "Only the first instruction of a Type 3 glyph may declare its metrics.");
            first = false;
            var spec = Signature(op);
            if (spec == null)
            {
                if (op is "obj" or "endobj" or "stream" or "endstream" ||
                    op=="R" && args is [..,double id,double generation] && id>=0 && generation>=0 &&
                    file.IsInteger(args[^2]) && file.IsInteger(args[^1]))
                    Error("7.8.2","indirect","Indirect objects and references are not content operands.");
                else if (op is "ID" or "EI") Error("8.9.7", "inline.context", "Image delimiter outside BI.");
                else if (compatibility == 0) Error("7.8.2", "operator.unknown", "Unrecognised operator outside a compatibility section.");
                return;
            }
            if (!defaultAppearance) Observe(op, compatibility);
            CheckOperatorProcedure();
            if (!pdf2 && literalPair && op is "TJ" or "Tj" or "'" or "\"" && args.LastOrDefault() is byte[] or object?[])
                Error("9.4.3","text.literal","Escape embedded parentheses in a PDF 1.7 text-showing literal.");
            if (outerLayer != 0 && op is "BMC" or "BDC" && args.FirstOrDefault() is not "OC")
                file.Diagnostics?.Advise("LayerNesting",
                    "Prefer optional sequences inside other marked content. Split the optional run when needed.",owner,"8.11.3.2");
            Context(state,args.FirstOrDefault() as string);
            if (!pdf2 && scope.IllustrationOwner!=null && marked?.InvalidIllustrationClip==true)
                Error("14.8.4.5","illustrationClip","Use the Clip tag on illustration clipping sequences and separate clipping from painting.");
            if (state.Stencil && op is "CS" or "cs" or "SC" or "SCN" or "sc" or "scn" or "rg" or "RG" or
                "k" or "K" or "G" or "g" or "sh" or "ri")
            {
                if (!state.GlyphStencil)
                    Error("8.6.8", "stencil.color", "An uncoloured pattern cannot specify colour.");
                else
                {
                    // A d1 glyph should avoid these operators. They are
                    // ignored without error, including their colour spaces.
                    if (!pdf2) file.ContentViolation("9.6.5", "content.stencil.color",
                        "Ignored colour operator in a Type 3 stencil.", owner, "Advice");
                    return;
                }
            }
            if (spec == "*")
            {
                ColorOperands(args, op[0] == 's' ? state.FillSpace : state.StrokeSpace);
                return;
            }
            if (args.Count != spec.Length)
            {
                Error("7.8.2", "operand.count", $"Expected {spec.Length} operands, found {args.Count}.");
                return;
            }
            for (int i = 0; i < spec.Length; i++)
            {
                bool valid = spec[i] switch
                {
                    '#' => args[i] is double,
                    'N' => args[i] is string,
                    'S' => args[i] is byte[],
                    'A' => args[i] is object?[],
                    'P' => args[i] is string or Dict,
                    _ => false
                };
                if (valid) continue;
                Error("7.8.2", "operand.type", $"Invalid operand {i + 1}.");
                return;
            }

            if (op is "BMC" or "BDC" or "MP" or "DP")
            {
                Location(out int? tagOwner);
                file.CheckMarkedTag((string)args[0]!,tagOwner);
            }
            RepeatingSetting(previous,args);
            bounds?.Operator(op, args, Error);
            double x = args.Count > 0 && args[0] is double number ? number : 0;
            switch (op)
            {
                case "d":
                    var dash = (object?[])args[0]!;
                    if (dash.Any(n => n is not double d || d < 0) || dash.Length != 0 && dash.All(n => n is 0.0))
                        Error("8.4.3.6", "dash", "A nonempty dash array requires nonnegative numbers and a positive length.");
                    if (pdf2 && dash.Length == 0 && args[1] is not 0.0)
                        Error("8.4.3.6", "dash.phase", "An empty dash array requires a zero phase in PDF 2.0.");
                    break;
                case "M" when pdf2 && x < 1: Error("8.4.3.5", "miter", "The PDF 2.0 miter limit must be at least 1."); break;
                case "w" when x < 0: Error("8.4.3.2", "width", "Line width cannot be negative."); break;
                case "w" when x == 0:
                    Location(out int? widthOwner);
                    file.HairlineAdvice(widthOwner);
                    break;
                case "J" or "j" when x is not (0 or 1 or 2) || !file.IsInteger(args[0]):
                    Error("8.4.3", "line.style", "Line cap and join styles must be 0, 1 or 2.");
                    break;
                case "i":
                    if (tiling) CellDeviceSetting("flatness");
                    if (x is < 0 or > 100)
                        Error(pdf2 ? "10.7.2" : "10.6.2", "flatness", "Flatness must be within 0 to 100.");
                    break;
                case "Tr":
                    if (!file.IsInteger(args[0]) || x is < 0 or > 7)
                        Error("9.3.6", "text.mode", "Text rendering mode must be an integer from 0 to 7.");
                    else if (inText && clippingText && x < 4)
                        Error("9.3.6", "text.clip", "Text clipping must continue until ET.");
                    else if (inText && x >= 4) clippingText = true;
                    break;
                case "TJ":
                    var items = (object?[])args[0]!;
                    if (items.Any(a => a is not (double or byte[])))
                        Error("9.4.3", "text.array", "TJ accepts only strings and numbers in its array.");
                    if (!appearanceFont && state.Font == null && items.Any(a => a is byte[] { Length: > 0 })) MissingFont();
                    break;
                case "Tj" or "'" or "\"" when !appearanceFont && state.Font == null && args[^1] is byte[] { Length: > 0 }:
                    MissingFont();
                    break;
                case "d0" or "d1" when args[1] is not 0.0:
                    Error("9.6.5", "glyph.width", "The vertical displacement of a Type 3 glyph must be zero.");
                    break;
                case "G" or "g" or "RG" or "rg" or "K" or "k" when args.Any(a => a is < 0.0 or > 1.0):
                    Error("8.6.8", "color.range", "Device colour operands must be between 0 and 1.");
                    break;
                case "Tf": Resource("Font", args[0]); break;
                case "gs":
                    var graphics = Resource("ExtGState", args[0]);
                    if (graphics != null)
                    {
                        bounds?.Parameters(graphics);
                        if (tiling && DeviceSettings.FirstOrDefault(k => file.Resolve(graphics.Get(k)) != null) is { } key)
                            CellDeviceSetting(key);
                        if (!pdf2 && state.Stencil && LegacyStencilSettings.Any(k => file.Resolve(graphics.Get(k)) != null))
                            Error("8.6.8","stencil.parameters","A stencil cannot set colour transfer, screening or ink generation.");
                    }
                    if (!pdf2 && inText && file.Resolve(graphics?.Get("TK")) != null)
                        Error("9.3.8", "text.knockout", "PDF 1.7 forbids setting TK between BT and ET.");
                    break;
                case "sh": Resource("Shading", args[0]); break;
                case "CS" or "cs" when !BuiltInSpace((string)args[0]!): Resource("ColorSpace", args[0]); break;
                case "Do":
                    var obj = Resource("XObject", args[0]);
                    if (obj != null && file.Name(obj.Get("Subtype")) == "Image")
                    {
                        bounds?.Image(obj, Error);
                        CheckImageProcedure(file.Resolve(obj.Get("ImageMask")) is true,file.Resolve(obj.Get("ColorSpace")));
                    }
                    else if (obj != null && file.Name(obj.Get("Subtype")) == "Form") RequireProcedure(ProcedureSets.PDF);
                    if (state.Stencil && obj != null && file.Name(obj.Get("Subtype")) == "Image" && file.Resolve(obj.Get("ImageMask")) is not true)
                        Error("8.6.8", "stencil.image", "Only mask images can be painted by a stencil program.");
                    break;
                case "BMC" when !pdf2 && args[0] is "Artifact":
                    file.Diagnostics?.Advise("ArtifactProperties","A property list can retain an artifact during reflow.",
                        owner,"14.8.2.2.2");
                    break;
                case "BMC" or "MP" when !pdf2 && args[0] is "TagSuspect":
                    Error("14.8.2.3.1","marked.suspect","TagSuspect requires a property list on a sequence.");
                    break;
                case "BDC" or "DP":
                    var properties = args[1] as Dict ?? Resource("Properties", args[1]);
                    if (outerLayer == 0 && op == "BDC" && args is ["OC",string] &&
                        file.Name(properties?.Get("Type")) is "OCG" or "OCMD") outerLayer = marks;
                    Location(out int? propertyOwner);
                    file.CheckPropertyUse((string)args[0]!,properties,args[1] is string,propertyOwner);
                    if (args[1] is Dict inline && inline.Get("Metadata") != null)
                        Error("14.3.2","marked.metadata","A metadata stream requires a named property list.");
                    if (args[0] is "OC" && args[1] is Dict direct && file.Name(direct.Get("Type")) is "OCG" or "OCMD")
                        Error("8.11.3.2","layer.property","Use a named Properties resource for optional content.");
                    if (!pdf2 && args[0] is "TagSuspect")
                    {
                        if (op!="BDC" || file.Resolve(properties?.Get("TagSuspect")) is not "Ordering")
                            Error("14.8.2.3.1","marked.suspect","Expected a TagSuspect sequence with Ordering.");
                        if (file.Resolve(file.Dictionary(file.Catalog.Get("MarkInfo"))?.Get("Suspects")) is not true)
                            Error("14.8.2.3.1","marked.suspectFlag","MarkInfo must declare Suspects for questionable ordering.");
                    }
                    if (pdf2 && args[0] is "AF" && file.Resolve(properties?.Get("MCAF")) != null)
                    {
                        if (op == "DP") Error("14.13.5", "mcaf-point", "An associated file requires a marked-content sequence.");
                        if (args[1] is not string)
                            Error("14.13.5", "mcaf-property", "Associated files require a named property dictionary.");
                    }
                    if (op == "BDC" && properties != null) SpanProperties((string)args[0]!,properties);
                    if (op == "BDC" && file.Resolve(properties?.Get("MCID")) is { } id)
                    {
                        string clause = pdf2 ? "14.7.5.3" : "14.7.4.2";
                        if (id is not double n || n < 0 || !file.IsInteger(id))
                            Error(clause, "marked.id", "MCID must be a nonnegative integer.");
                        else if (!ids.Add(n))
                            Error(clause, "marked.id", $"MCID {n} occurs more than once in this content stream.");
                        else if (ids.Count > 1_000_000) throw new InvalidDataException("PDF marked identifier limit.");
                    }
                    break;
            }
        }

        void SpanProperties(string tag,Dict properties)
        {
            if (tag == "Artifact") ArtifactProperties(properties);
            // 14.9.2.3. A structural MCID obtains its language from the
            // hierarchy. Lang metadata on it is not a Span override.
            if (file.Resolve(properties.Get("Lang")) is { } lang)
            {
                if (tag != "Span" && !(pdf2 && tag == "Artifact") && file.Resolve(properties.Get("MCID")) == null)
                    Error("14.9.2","marked.span","A language override needs a Span tag.");
                if (lang is not byte[] data || file.CheckedText(data,owner:properties.Number ?? owner) is {Length:>0} value &&
                    !PdfLanguage.Valid(value))
                    Error("14.9.2","marked.language","Expected an empty string or a language tag.");
            }
            foreach (var key in new[] { "ActualText","Alt","E" })
            {
                if (file.Resolve(properties.Get(key)) is not { } entry) continue;
                string clause = key == "ActualText" ? "14.9.4" : key == "Alt" ? "14.9.3" : "14.9.5";
                if (tag != "Span" && !(pdf2 && tag == "Artifact"))
                    Error(clause,"marked.span",$"Use the Span tag with the {key} property.");
                if (entry is not byte[] data)
                    Error(clause,"marked.text",$"{key} must be a text string.");
                else file.CheckedText(data,owner:properties.Number ?? owner);
            }
        }

        void ArtifactProperties(Dict item)
        {
            const string clause = "14.8.2.2.2";
            var type = file.Resolve(item.Get("Type"));
            if ((type is "Background" || file.Resolve(item.Get("Subtype"))!=null) && string.CompareOrdinal(file.Version,"1.7")<0)
                Error(clause,"artifact.version","Background and artifact Subtype require PDF 1.7 or later.");
            if (type is not (null or "Pagination" or "Layout" or "Page" or "Background"))
                Error(clause,"artifact.type","Invalid artifact type.");
            var bounds = file.Resolve(item.Get("BBox"));
            if (bounds == null ? !pdf2 && type is "Background" :
                bounds is not object?[] {Length:4} box || box.Any(v => file.Resolve(v) is not double))
                Error(clause,"artifact.bounds","Expected four artifact bounds. PDF 1.7 background artifacts require bounds.");
            if (file.Resolve(item.Get("Attached")) is { } edges &&
                (type is not ("Pagination" or "Background") ||
                 edges is not object?[] {Length: >=1 and <=4} list ||
                 list.Any(v => file.Resolve(v) is not ("Top" or "Left" or "Right" or "Bottom"))))
                Error(clause,"artifact.edges","Expected one to four pagination or background edges.");
            if (type is "Background" && file.Resolve(item.Get("Attached"))!=null &&
                crop is [var x,var y,var r,var t] && file.Rectangle(bounds) is [var x0,var y0,var x1,var y1] &&
                (x0>x || y0>y || x1<r || y1<t))
                Error(clause,"artifact.partial","Only a full-page background artifact may specify Attached.");
            if (file.Resolve(item.Get("Subtype")) is not (null or string))
                Error(clause,"artifact.subtype","Artifact Subtype must be a name.");
            else if (file.Resolve(item.Get("Subtype")) is string subtype)
            {
                if (type is not "Pagination")
                    file.Diagnostics?.Advise("ArtifactPagination","Prefer a Pagination artifact for a subtype.",owner,clause);
                if (subtype is not ("Header" or "Footer" or "Watermark") &&
                    !(pdf2 && subtype is "PageNum" or "LineNum" or "Redaction" or "Bates") &&
                    PdfDeveloperRegistry.Classify(subtype,pdf2) is not ("Second" or "Third"))
                    file.Diagnostics?.Advise("ArtifactSubtypeName",
                        "Check the developer naming convention for an additional artifact subtype.",owner,clause);
            }
        }

        void MissingFont()
        {
            // A form can use the current font at the invocation site.
            if (!detached) Error("9.3.1", "text.font", "Text shown without a selected font.");
        }

        Dict? Resource(string category, object? key)
        {
            if (inherited)
            {
                if (!reportedInheritance && (glyph || !pdf2))
                    file.ReportUnboundResource(category,(string)key!,glyph);
                reportedInheritance = true;
                return null;
            }
            file.NotePageResource(resources,category,(string)key!);
            var names = file.Dictionary(resources.Get(category));
            var value = file.Resolve(names?.Get((string)key!));
            if (value != null && file.Version is "1.0" or "1.1")
                file.LegacyFormName(owner,category,(string)key!,names!,value);
            if (!PdfFile.ValidResource(category, value)) Error("7.8.3", "resource", $"Missing or invalid {category} resource /{key}.");
            return value as Dict;
        }

        void ColorOperands(List<object?> args, object? space)
        {
            if (detached && space == null)
            {
                // The caller's colour space determines the number of components.
                int n = args.Count;
                if (op is "SCN" or "scn" && n > 0 && args[^1] is string) Resource("Pattern", args[--n]);
                else if (n == 0) Error("8.6.8", "color.count", "Expected colour operands.");
                if (args.Take(n).Any(x => x is not double)) Error("8.6.8", "color.type", "Colour components must be numbers.");
                return;
            }
            string color = ColorSpaceName(file, space);
            if (op is "SC" or "sc" && color is "Pattern" or "DeviceN" or "Separation" or "ICCBased")
                Error("8.6.8", "color.operator", "This colour space requires SCN or scn.");
            int count = CountComponents(file, space);
            string sampleFamily = color;
            if (color == "Pattern")
            {
                if (args.Count == 0 || args[^1] is not string)
                {
                    Error("8.6.8", "pattern.name", "Expected a pattern name as final operand.");
                    return;
                }
                var pattern = Resource("Pattern", args[^1]);
                var basis = file.Array(space).ElementAtOrDefault(1);
                if (pattern != null && (file.Num(pattern.Get("PaintType")) == 2) != (basis != null))
                    Error("8.7.3", "pattern.base", "The pattern paint type and underlying colour space disagree.");
                count = basis == null ? 0 : CountComponents(file, basis);
                if (basis != null) sampleFamily = ColorSpaceName(file,basis);
            }
            if (args.Count != count + (color == "Pattern" ? 1 : 0))
                Error("8.6.8", "color.count", $"Expected {count} numeric colour components.");
            else for (int i = 0; i < count; i++)
                if (args[i] is not double component)
                {
                    Error("8.6.8", "color.type", "Colour components must be numbers.");
                    break;
                }
                else if (UnitSamples(sampleFamily) && component is < 0 or > 1)
                {
                    Error("8.6.8", "color.range", $"{sampleFamily} components must be between 0 and 1.");
                    break;
                }
        }

        // ISO 32000-1/-2 Figure 9. A clipping operator is itself part of the
        // path, and must be immediately followed by a path-painting operator.
        void Context(State state,string? tag)
        {
            if (!pdf2 && (marked!=null || op is "BMC" or "BDC") &&
                (marked ??= new()).Visit(op,state.Font?.Type3==null ? state.Mode : 0,tag:tag))
                Error("14.6.3","marked.clipState","A marked clipping sequence cannot enclose q or Q.");
            bool construct = op is "m" or "re" or "l" or "c" or "v" or "y" or "h";
            bool paint = op is "S" or "s" or "F" or "f" or "f*" or "B" or "B*" or "b" or "b*" or "n";
            if (op is not ("BX" or "EX"))
            {
                if (clip && !paint)
                    Error("8.5.4", "path.clip", "Clipping must immediately precede path painting.");
                else if (path && !construct && !paint && op is not ("W" or "W*"))
                    Error("8.2", "path.interrupted", "Unexpected operator inside a path.");
            }
            // Table 51 of PDF 1.7 places q/Q with cm outside text
            // objects. PDF 2.0 moves the stack pair to the general group.
            if (inText && !pdf2 && op is "q" or "Q")
                Error("8.2", "text.specialState", "In PDF 1.7 save and restore the graphics state outside text objects.");
            if (inText && (construct || paint || op is "W" or "W*" or "cm" or "Do" or "sh" or "BI"))
                Error("8.2", "text.object", "A graphics object cannot interrupt a text object.");
            if (construct)
            {
                if (!path && op is not ("m" or "re"))
                    Error("8.5.2", "path.point", "Path has no current point.");
                path = true;
            }
            else if (op is "W" or "W*")
            {
                if (!path) Error("8.5.4", "path.empty", "A clipping operator requires a path.");
                clip = true;
            }
            else if (paint)
            {
                // ISO 32000-2 EC3 #549 (8.5.3.1) ignores painting without a
                // current path. It does not relax the clipping or text grammar.
                if (!pdf2 && !path && op != "n") Error("8.5.3", "path.empty", "Painting operator without a path.");
                clip = path = false;
            }
            switch (op)
            {
                case "BT":
                    if (inText) Error("9.4.1", "text.nested", "Nested BT.");
                    clippingText = state.Mode >= 4;
                    inText = true;
                    Push("ET");
                    break;
                case "ET":
                    if (!inText) Error("9.4.1", "text.end", "ET without BT.");
                    else Pop();
                    inText = clippingText = false;
                    break;
                case "Td" or "TD" or "Tm" or "T*" or "TJ" or "Tj" or "'" or "\"" when !inText:
                    Error("9.4", "text.outside", "Text positioning and showing require a text object.");
                    break;
                case "BMC" or "BDC": marks++; Push("EMC"); break;
                case "EMC":
                    if (marks == 0) Error("14.6", "marked.end", "EMC without BMC or BDC.");
                    else
                    {
                        if (marks == outerLayer) outerLayer = 0;
                        marks--;
                        Pop();
                    }
                    break;
                case "q":
                    if (++saves == 29)
                        file.Advise("DeepGraphicsState", "Graphics state nesting exceeds 28 saves in this program.", owner);
                    if (pdf2)
                    {
                        Push("Q");
                        savedClipModes.Push(inText && clippingText);
                    }
                    break;
                case "Q":
                    if (saves == 0) Error("8.4.2", "graphics.end", "Q without q.");
                    else
                    {
                        saves--;
                        if (pdf2)
                        {
                            Pop();
                            if (!savedClipModes.Pop() && inText && clippingText)
                                Error("9.3.6","text.clip","Q cannot end clipping text mode before ET.");
                        }
                    }
                    break;
                case "BX": sections++; if (pdf2) Push("EX"); break;
                case "EX":
                    if (sections == 0) Error("7.8.2", "compatibility.end", "EX without BX.");
                    else { sections--; if (pdf2) Pop(); }
                    break;
            }
        }

        // Marked content and text must nest in both editions. ISO 32000-2
        // 7.8.2 and 14.6.1 (erratum 302) explicitly include q/Q and BX/EX.
        void Push(string end)
        {
            if (nesting.Count >= 4096) throw new InvalidDataException("PDF validation nesting limit.");
            nesting.Push(end);
        }

        void Pop()
        {
            if (nesting.TryPop(out var expected) && expected != op)
                Error(pdf2 ? "7.8.2" : "14.6", "nesting", $"Expected {expected} before {op}.");
        }

        public void InlineImage(Dict image, State state, bool missingSeparator)
        {
            file.Diagnostics!.Programs.Operator("ID");
            file.Diagnostics.Programs.Operator("EI");
            bounds?.Image(image, Error);
            file.CheckFilters(image, "Filter", "DecodeParms", inline:true);
            if (missingSeparator)
                Error("8.9.7","inline.separator","Binary image data requires whitespace after ID.");
            // Count the encoded payload alone. An incorrect L cannot hide an
            // oversized image or turn a short valid payload into a large one.
            if (image.Stream is { Length: > 4096 })
            {
                const string reason = "The encoded inline image contains more than 4096 bytes.";
                if (!pdf2) Error("8.9.7","inline.extent",reason);
                else
                {
                    Location(out int? number);
                    file.Diagnostics.Advise("InlineExtent",reason,number,"8.9.7");
                }
            }
            if (pdf2 && image.Get("Length") == null)
                Error("8.9.7", "inline.missingLength", "PDF 2.0 inline images require Length or L.");
            if (image.Get("Length") is { } length && (!file.IntegerValue(length) || (double)length != image.Stream?.Length))
                Error("8.9.7", "inline.length", "L must equal the encoded byte length of the inline image.");
            if (image.Get("Interpolate") is not (null or bool) || image.Get("ImageMask") is not (null or bool))
                Error("8.9.7", "inline.flags", "Inline Interpolate and ImageMask values must be Boolean.");
            if (image.Get("Intent") is not (null or string))
                Error("8.9.7", "inline.intent", "The rendering intent must be a name.");
            if (image.Get("ColorSpace") is object?[] definition &&
                definition is not ["Indexed" or "I", "DeviceGray" or "DeviceRGB" or "DeviceCMYK" or "G" or "RGB" or "CMYK", double, byte[]])
                Error("8.9.7", "inline.colorArray", "A direct inline array requires an Indexed colour space, a device base and a byte-string palette.");
            if (!file.IntegerValue(image.Get("Width"), 1) || !file.IntegerValue(image.Get("Height"), 1))
                Error("8.9.7", "inline.size", "Inline image dimensions must be positive integers.");
            bool mask = image.Get("ImageMask") is true;
            if (image.Get("BitsPerComponent") is { } bits && !file.IsInteger(bits))
                Error("8.9.7", "inline.bits", "BitsPerComponent must be an integer.");
            if (state.Stencil && !mask) Error("8.6.8", "stencil.image", "Expected a mask image inside a stencil.");
            if (mask && (image.Get("ColorSpace") != null || image.Get("BitsPerComponent") is not (null or 1.0)))
                Error("8.9.7", "inline.mask", "An inline image mask must omit the colour space and use one bit per sample.");
            if (!mask && ImageCodec(file, image) != "JPXDecode")
            {
                if (image.Get("BitsPerComponent") is not (1.0 or 2.0 or 4.0 or 8.0 or 16.0))
                    Error("8.9.7", "inline.bits", "A sample depth of 1, 2, 4, 8 or 16 bits is required.");
                if (image.Get("ColorSpace") is not (string or object?[]))
                    Error("8.9.7", "inline.color", "The inline image requires a colour space.");
            }
            var space = image.Get("ColorSpace");
            if (space is string cs && cs is not ("DeviceGray" or "DeviceRGB" or "DeviceCMYK" or "G" or "RGB" or "CMYK"))
            {
                if (file.Version is "1.0" or "1.1")
                    Error("8.9.7","inline.spaceVersion","Inline colour resource names require PDF 1.2 or later.");
                Resource("ColorSpace", cs);
                space = inherited ? null : file.Resolve(file.Dictionary(resources.Get("ColorSpace"))?.Get(cs));
                if (ColorSpaceName(file,space) == "Pattern")
                    Error("8.9.7","inline.color","An image cannot use a Pattern colour space.");
            }
            CheckImageProcedure(mask,space);
            if (image.Get("ColorSpace") is object?[] indexed && indexed is ["Indexed" or "I",string basis,double high,byte[] palette] &&
                (!file.IsInteger(indexed[2]) || high < 0 || high > 255 || palette.Length != ((int)high+1)*CountComponents(file,basis)))
                Error("8.9.7","inline.palette","Inline Indexed data require a complete palette for every entry.");
            if (image.Get("Decode") is { } range)
            {
                int count = mask ? 1 : space == null ? 0 : CountComponents(file,space);
                if (range is not object?[] values || values.Length == 0 || values.Length % 2 != 0 ||
                    count > 0 && values.Length != 2 * count || values.Any(value => value is not double) ||
                    mask && values is not ([0.0,1.0] or [1.0,0.0]))
                    Error("8.9.7","inline.decode","Expected one Decode pair per component or a mask polarity pair.");
            }
            if (image.Get("BitsPerComponent") is 16.0 && file.Version is "1.0" or "1.1" or "1.2" or "1.3" or "1.4")
                Error("8.9.7","inline.bitsVersion","Sixteen-bit inline samples require PDF 1.5.");
            try { file.InspectInlineSamples(image,space,ImageCodec(file,image)); }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { file.Diagnostics.Failure(ex); }
        }

        public void Finish(List<object?> args, int end)
        {
            offset = end;
            op = "end";
            if (first && glyph) Error("9.6.5", "glyph.declaration", "Empty Type 3 program.");
            if (args.Count > 0) Error("7.8.2", "operand.trailing", "Operands remain without an operator.");
            if (path || clip) Error("8.5.3", "path.open", "Unterminated path.");
            if (inText) Error("9.4.1", "text.open", "Missing ET.");
            if (marks != 0) Error("14.6", "marked.open", "Missing EMC.");
            if (ids.Any(id => id >= ids.Count))
                file.Diagnostics?.Advise("SparseMarkedIds","Dense MCIDs starting at zero keep ParentTree arrays compact.",
                    owner,pdf2 ? "14.7.5.5" : "14.7.4.4");
            if (saves != 0) Error("8.4.2", "graphics.open", "Missing Q.");
            if (sections != 0) Error("7.8.2", "compatibility.open", "Missing EX.");
        }
    }
}
