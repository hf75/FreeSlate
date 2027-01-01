using System.Diagnostics;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.Json;
using Fidelity.Compare;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using SkiaSharp;

Console.OutputEncoding = Encoding.UTF8;
return args is ["check-session"] ? CheckSession.Serve(RunCommand) : RunCommand(args);

static int RunCommand(string[] args,CheckSession.Payload? snapshot=null)
{
if (args.Length == 0)
{
    Console.Error.WriteLine("""
        PdfCheck local-fonts file.pdf directory [--memory]    read first page from an isolated font inventory
        PdfCheck unicode-profile    check the fixed Unicode 3.2 test sequences
        PdfCheck scan directory [--draw]    unique documents as JSON lines
        PdfCheck amend file.pdf new-output.pdf edit.json    append one combined revision
        PdfCheck amend-contract file.pdf    staged write and session checks
        PdfCheck office-pdf file.docx new.pdf [--archive] [--without-bookmarks] [--hidden]    a Word, PowerPoint or Excel file as PDF
        PdfCheck office-pdf-each list.txt directory    the same for many, one path per line
        PdfCheck full-copy file.pdf new.pdf [options.json]    write the document completely anew
        PdfCheck full-copy-each list.txt directory [options.json]    the same for many, source and name per line
        PdfCheck raster-pages new.pdf [--pdf20] [--object-streams]    scan pages as JSON on stdin
        PdfCheck static-copy file.pdf new.pdf [--pdf20] [--navigation] [--pages 2,1] [--protect | --recipients]
        PdfCheck redact-copy file.pdf new.pdf [--pdf20] [--dpi 144] [--overlays]
        PdfCheck static-metadata file.pdf new.pdf [--pdf20]    new metadata as JSON on stdin
        PdfCheck static-contract file.pdf    cancellation and stream contract checks
        PdfCheck static-check scratch-directory [--navigation]    hash-bound local page ranges on stdin
        PdfCheck access file.pdf    check allowed operations without exporting data
        PdfCheck replay file.pdf -|recorded-type-list commands    inert action and presentation checks
        PdfCheck transition file.pdf output.bgra fraction ...    transition between two pages
        PdfCheck navigation-audit file.pdf    outline page numbers, levels and local page link numbers
        PdfCheck postscript file.pdf new.ps [options.json [--profile input.icc]]   calibrated opaque Level 3 print job
        PdfCheck part-pages file.pdf page [objectNumbers]    part ancestry and pages in selected production order
        PdfCheck web-capture file.pdf [--url URL] [--id HEX] [--object number] [--pages 2,1] [--hash-requests]
            [--at timestamp] [--settings converter] [--matches URL] [--names JSON]
        PdfCheck press-condition file.pdf page index [--profile local.icc] [--bind] [--spectra] [--schema local.xsd]...
        PdfCheck press-traps file.pdf page output.pdf job.json [--separate 1.7|2.0] [--compress]
        PdfCheck associate-files file.pdf request.json output.pdf [--compress]
        PdfCheck part-edit file.pdf request.json output.pdf [--compress]
        PdfCheck press-opi file.pdf object [--proof pixels.json]
        PdfCheck press-opi file.pdf --edit request.json output.pdf [--compress]
        PdfCheck calculator    evaluate type 4 expressions from JSON lines on stdin
        PdfCheck capture-keys    calculate Web Capture identifiers, URL keys and unique names from JSON lines on stdin
        PdfCheck signature-choices file.pdf field handler [encoding ...]    inspect signing preferences
        PdfCheck rich-versions    compare two rich text producer versions per JSON line
        PdfCheck language-tags    validate one language identifier per line on stdin using the embedded registry
        PdfCheck structure-layout file.pdf [options.json]    resolved tag attributes and layout of measured content
        PdfCheck structure-audit file.pdf [--reading]    hashes of structural identifiers and reading order
        PdfCheck inspect file.pdf [page] [--layer index on|off]
        PdfCheck check-session    read-only binary test protocol for repeated validation and inspection
        PdfCheck font-outlines filename sfnt|raw    measure every unhinted outline and advance
        PdfCheck cmap map-name    read one hexadecimal source code per line, emit resolved CIDs
        PdfCheck coordinates file.pdf page dpi x y    default user to device coordinates and back
        PdfCheck group-colors file.pdf page [--output-intent index]
        PdfCheck transparency file.pdf page    inspect page programs using Annex Q
        PdfCheck fragment file.pdf fragment    resolve Annex O parameters without external I/O
        Append --embedded to inspect one selected PDF, or --fdf uri path or --xfdf uri path for caller-supplied field data.
        PdfCheck collection file.pdf commands.json [copy.pdf]    navigate or save a collection revision
        PdfCheck extension-order 1.7|2.0    extension publications in chronological order as JSON on stdin
        PdfCheck file-specs file.pdf    typed indirect specifications and local resource fork hashes
        PdfCheck file-specs file.pdf --candidates F hexbytes [system]    unembedded name matches
        PdfCheck file-coverage file.pdf page property-index dpi   isolated alpha coverage
        PdfCheck file-marks file.pdf [page]    marked property use and actual file associations
        PdfCheck file-refs file.pdf [--history]    references in context and previous saves
        PdfCheck file-path hex-bytes [--base hex-bytes | --url-base url]    byte-level conversion only
        PdfCheck linear-copy file.pdf new.pdf [--pdf20] [--open 2] [--pages 2,1]
        PdfCheck preview file.pdf output.png [page]    linearized range preview
        PdfCheck revised-session file.pdf output-directory 2,1,3 [--offset=N]
        PdfCheck preview-session file.pdf output-directory 2,1,3 [--progress] [--contract] [--navigate] [--offset=N]
        PdfCheck hints file.pdf    inspect linearized hint tables
        PdfCheck attachment-access file.pdf    test optional recipient for each EFOpen payload
        PdfCheck stored-stream input.pdf object-number [start count output.bin]
        PdfCheck stored-stream input.pdf object-number --decode maximum-bytes [start count] output.bin
        PdfCheck payload-independent encrypted.pdf new.pdf    generate and verify a fresh independent name
        PdfCheck payload-wrapper encrypted.pdf new.pdf [name.pdf [handler-version]]
        PdfCheck payload-privacy wrapper.pdf    Supply private source and optional key evidence as JSON on stdin.
        PdfCheck embedded-check file.pdf [--index n] [--depth n] [--files n] [--bytes n] [--password-for path]
        PdfCheck comments file.pdf page    stored comment threads, groups and review states
        PdfCheck measure file.pdf page x1 y1 x2 y2 [x1 y1 x2 y2 ...]    default user coordinates
        PdfCheck measure-path file.pdf page open|closed x1 y1 x2 y2 [x3 y3 ...]    path length and polygon area
        PdfCheck geo-position file.pdf object x y [z]    local map coordinates
        PdfCheck map-page file.pdf page x y [x y ...]    default user coordinates
        PdfCheck map-host-check file.pdf page x y [x y ...]    synthetic display callback for tests
        PdfCheck registration file.pdf object | page viewport-index    map control points and point data
        PdfCheck requirements file.pdf    evaluate presentation capabilities without rendering
        PdfCheck print-copy file.pdf output.pdf [--settings | --sheets]   JSON print preset or sheet array on stdin
        PdfCheck page-labels file.pdf [page offset count]    display labels or a slice of one exact label
        PdfCheck preferred-page file.pdf out.png page [--print]    area and clip from ViewerPreferences
        PdfCheck search file.pdf phrase [--case] [--logical]
        PdfCheck render file.pdf out [dpi] [page] [--scan] [--export] [--pdf20] [--navigation]
        PdfCheck validate file.pdf [--registered-names names.json]    JSON diagnostics, 0 no findings, 1 violations, 3 incomplete
        PdfCheck validate-with-options file.pdf issue-limit [cmyk.icc|-] [system | font-directory ...]
            [--registered-names registry.json] [--external object generation encoded-file]...
        Append --external object generation data-file to validate or render one file. Repeat for more streams.
        PdfCheck validate directory   JSON lines for unique documents, same exit codes, 2 empty or I/O error
        PdfCheck changes file.pdf    check later saves under the original signature transforms
        PdfCheck history file.pdf [--validate]    revision chain and optional per-revision checks
        PdfCheck trust file.pdf --root root.pem [--intermediate issuer.pem] [--crl issuer.crl] [--ocsp response.der] [--at 2026-01-01T00:00:00Z]
            [--tsa-policy oid] [--certificate-policy oid] [--accuracy-us n] [--nonce hex] [--ordered true]
            [--max-skew-seconds n] [--tsa-extension oid=sha256] [--strict-extensions true]
            [--usage-rights-signer sha256]
            [--require-timestamp true] [--allow-legacy true] [--embedded-evidence true] [--archive true]
        PdfCheck rich-media file.pdf index allow|deny [steps]    inspect and exercise configurations
        PdfCheck artwork file.pdf index deny|allow [steps...]      inspect or activate a 3D view
        PdfCheck deprecations file.pdf profile-info|profile-bounds|profile-paint|profile-screen|profile-targets|profile-invalid
        PdfCheck deprecations file.pdf -2|-1|annotation-index|copy|upgrade|rotate|field|capture    compare opt-in PDF 2.0 policies
        PdfCheck artwork-markup file.pdf new-output.pdf request-json    checked 3D comment revision
        PdfCheck xfa-open file.pdf render|decline|record|refuse-script|invalid|cancel|reject    explicit XFA opening checks
        PdfCheck alternate file.pdf [index resource destination]    alternate presentations
        PdfCheck media-form file.pdf index asset destination.png    show a Form clip
        PdfCheck media-plan file.pdf media-index profile.json|- [commands]    in-memory timeline
        PdfCheck extract-media file.pdf media-index asset-index output.bin [--wave [start-sec end-sec]]    zero-based
        PdfCheck halftone file.pdf page state-name dpi output.png [colorant]
        PdfCheck screen-levels file.pdf page state-name dpi width levels [colorant] < samples.json
        PdfCheck icc source.icc target.icc samples.json intent bpc
        PdfCheck boundaries file.pdf page output.png [options.json]    inspect document boundaries and preview box guidelines
        PdfCheck simulate file.pdf page dpi output.png [--box name] [--spot-color name RRGGBB] [--dots|--levels N] [--halftones classic|object] [--scan] [--gain]
                          [--profile cmyk.icc | --output-intent index]
        PdfCheck plate file.pdf page colorant dpi output.png [--box name] [--dots|--levels N] [--halftones classic|object] [--scan] [--gain] [--calibration hex] [--threshold value]
            [--spots comma-list] [--profile target.icc] [--omit-traps] [--trap-state name] [--trapping job-json]
        PdfCheck extract-revision file.pdf number output.pdf    exact prefix, oldest revision is 1
        PdfCheck metadata file.pdf [source]             metadata owners, source decisions and optional graph
        PdfCheck edit-metadata file.pdf output.pdf edit.json    update document fields in a separate revision
        PdfCheck rotate file.pdf output.pdf page degrees [page degrees ...]    absolute clockwise rotations
        Annotation states: --appearance page annotation-index Normal|Rollover|Down
                           --note page annotation-index open|closed|default
        Interaction: --areas page --input Move|Press|Release|Cancel|Focus|Blur|Activate page index|x,y|-
        For inspect and render, put [--font-directory dir]... after any positional numbers and before other options.
        Options for inspect and render: --proof target.icc --mix-inks --config n --usage View|Print|Export --zoom ratio --lang tag --activate-layer page annotation-index
        Edit fields: --select field indices --edit field value --edit-selection field indices --preview-edit field value
        PdfCheck save-form input.pdf new-output.pdf --set field value
        PdfCheck fdf input.fdf [embedded-index | --field-sha256 field] | named-pages input.pdf
        PdfCheck fdf-series input.pdf field first second   check repeated FDF Differences
        PdfCheck fdf-advance input.pdf later.pdf | fdf-revision input.pdf request.fdf
        PdfCheck fdf-hooks input.pdf input.fdf mode   inert callback order test
        PdfCheck fdf-types media-type ...   check FDF media type aliases
        PdfCheck fdf-annotations base.pdf markup.fdf new.pdf
        PdfCheck fdf-pages base.pdf pages.fdf new.pdf [--source file-key supplied.pdf]
        PdfCheck fdf-fields base.pdf fields.fdf new.pdf [--source file-key supplied.pdf] [--local-actions]
        PdfCheck external-reads file.pdf object-number             JSON array of encoded byte sources on stdin
        PdfCheck font-metrics file.pdf number [glyph-class]    descriptor of a font object
        PdfCheck font-metrics file.pdf --page page resource [glyph-class]    descriptor of a page font
        PdfCheck font-retention file.pdf stream-number source.ttf    original TrueType tables missing in the font stream
        PdfCheck font-name font.ttf [host-face-name]    JSON with the simple TrueType BaseFont name
        PdfCheck ps-fragment file.pdf object-number language-level    JSON with inert base64 program bytes
        PdfCheck ps-listed file.pdf page language-level [form ...] name    require the listed-font subset
        PdfCheck ps-resources file.pdf page language-level [form ...] name    static resource matches only
        PdfCheck ps-font-log file.pdf [--external object generation file]...    check a supplied invocation log on stdin
        PdfCheck evaluate-function file.pdf object-number          JSON array of numeric input rows on stdin
        PdfCheck compare-objects left.pdf right.pdf [--xobjects]    JSON object number pairs on stdin
        PdfCheck submit input.pdf new-output flags|click x y   offline, prepares data only
        PdfCheck import-action input.pdf fdf|xfdf|values|blocked data   local field update from an approved source
        Local forms: --fdf-out output.fdf --form-copy output.pdf --rich field xhtml --fdf-in input.fdf
        Form data: --xfdf-in fields.xfdf --set field value [--set field value] --reset field --xfdf-out fields.xfdf
        Local actions: --activate page annotation-index | --event page annotation-index|page|document trigger
        PdfCheck compare reference.png candidate.png diff.png
        Set FREESLATE_PDF_PASSWORD to open a protected file.
        Set FREESLATE_PDF_CERT_PEM and FREESLATE_PDF_KEY_PEM to explicit PEM file paths for recipient encryption.
        """);
    return 2;
}

if (args is ["font-outlines", var outlineFile, var outlineKind] && outlineKind is "sfnt" or "raw")
{
    byte[] data = File.ReadAllBytes(outlineFile);
    var cff = outlineKind == "raw" ? new FreeSlate.Pdf.PdfCff(data) : new FreeSlate.Pdf.PdfSfnt(data,default).Compact;
    if (outlineKind == "raw") data = cff!.AsOpenType(data);
    using var face = new FreeSlate.Text.FontData(data,"Check","Check");
    int count = System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(face.Table("maxp")!.AsSpan(4));
    using var output = new StreamWriter(Console.OpenStandardOutput(),new UTF8Encoding(false),65536);
    output.WriteLine(JsonSerializer.Serialize(new { face.UnitsPerEm, count, badGlyph = cff?.BadGlyph, isCid = cff?.IsCid }));
    for (uint gid = 0; gid < count; gid++)
    {
        double? width = cff?.Advances[gid];
        if (width is { } w && !double.IsFinite(w)) width = null;
        output.WriteLine(JsonSerializer.Serialize(new { gid, width, advance = face.GlyphAdvance(gid), path = face.Outline(gid) }));
    }
    return 0;
}

if (args is ["cmap", var encodingName])
{
    var map = FreeSlate.Pdf.PdfCMap.Find(encodingName);
    if (map == null) return 2;
    using var output = new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false), 65536);
    while (Console.ReadLine() is { } source)
    {
        if (source.Length is not (2 or 4 or 6 or 8) ||
            !uint.TryParse(source, System.Globalization.NumberStyles.AllowHexSpecifier,
                System.Globalization.CultureInfo.InvariantCulture, out uint code)) return 2;
        int n = source.Length/2;
        int cid = map.Cid(n,code) ?? map.Cid(n,code,fallback:true) ?? 0;
        output.WriteLine(cid);
    }
    return 0;
}

// Optional encoded data are bound to an exact stream object by the caller.
// Never reinterpret a file specification from the PDF as a local path.
List<PdfExternalStream>? externalInputs = null;
if (args[0] is "validate" or "render" or "inspect" or "ps-font-log" or "validate-with-options" &&
    args.Length >= 3 && Array.IndexOf(args,"--external",2) is >= 2 and var firstExternal)
{
    if (Directory.Exists(args[1]) || (args.Length-firstExternal)%4 != 0 ||
        args.Length-firstExternal > 4*4096 || args[0]=="render" && firstExternal<3) return 2;
    int remainingExternal = 128 << 20;
    var keys = new HashSet<(int,int)>();
    externalInputs = [];
    try
    {
        for (int i=firstExternal;i<args.Length;i+=4)
        {
            if (args[i]!="--external" || !int.TryParse(args[i+1],out int obj) || obj<=0 ||
                !int.TryParse(args[i+2],out int generation) || generation is <0 or >=65535 ||
                !keys.Add((obj,generation))) return 2;
            using var source = File.OpenRead(args[i+3]);
            if (source.Length > remainingExternal) return 2;
            var bytes = new byte[(int)source.Length];
            remainingExternal -= bytes.Length;
            source.ReadExactly(bytes);
            externalInputs.Add(new(obj,generation,bytes));
        }
    }
    catch (Exception e) when (e is IOException or ArgumentException or UnauthorizedAccessException)
    {
        Console.Error.WriteLine("Unable to read the supplied external data.");
        return 2;
    }
    args = args[..firstExternal];
}
FreeSlate.Fonts.FontLocator? selectedFonts = null;
if (args[0] is "render" or "inspect")
{
    int first = args[0] == "render" ? 3 : 2;
    int end = first + (args[0] == "render" ? 2 : 1);
    while (first < end && first < args.Length && int.TryParse(args[first], out _)) first++;
    int next = first;
    var paths = new List<string>();
    while (next < args.Length && args[next] == "--font-directory")
    {
        if (paths.Count >= 16 || next+1 == args.Length || !Directory.Exists(args[next+1])) return 2;
        paths.Add(args[next+1]);
        next += 2;
    }
    if (paths.Count > 0)
    {
        selectedFonts = new FreeSlate.Fonts.FontLocator(paths.Distinct(StringComparer.Ordinal), []);
        args = [..args[..first], ..args[next..]];
    }
}
var password = Environment.GetEnvironmentVariable("FREESLATE_PDF_PASSWORD");
var actionResults = new List<PdfActionResult>();
var formResults = new List<PdfFormResult>();
var pointerResults = new List<PdfAnnotationUpdate>();
var areas = new List<PdfAnnotationArea>();
void Configure(PdfDocument pdf)
{
    var options = new Dictionary<string, string>();
    var layers = new List<(int Index, bool Visible)>();
    var actions = new List<(int Page, int Index)>();
    var events = new List<(int Page, string Owner, string Trigger)>();
    var values = new Dictionary<string, List<string>>();
    var reset = new List<string>();
    var edits = new List<(string Op,string Name,string Value)>();
    var pointer = new List<(PdfAnnotationInput Kind, int Page, string Hit)>();
    var query = new List<int>();
    for (int i = args[0] is "render" or "save-form" ? 3 : 2; i < args.Length; i++)
    {
        string key = args[i];
        switch (key)
        {
            case "--proof": pdf.ProofProfile = new PdfColorProfile(File.ReadAllBytes(args[++i])); break;
            case "--output-intent": pdf.OutputIntentIndex = int.Parse(args[++i]); break;
            case "--mix-inks": pdf.UseInkMixingHints = true; break;
            case "--layer": layers.Add((int.Parse(args[++i]), args[++i] == "on")); break;
            case "--areas": query.Add(int.Parse(args[++i])); break;
            case "--input":
                pointer.Add((Enum.Parse<PdfAnnotationInput>(args[++i],true),int.Parse(args[++i]),args[++i]));
                break;
            case "--note":
                pdf.SetAnnotationNote(int.Parse(args[++i]),int.Parse(args[++i]),args[++i] switch
                {
                    "open" => true, "closed" => false, "default" => null,
                    _ => throw new ArgumentException("Expected open, closed or default.")
                });
                break;
            case "--appearance": pdf.SetAnnotationAppearance(int.Parse(args[++i]), int.Parse(args[++i]), Enum.Parse<PdfAppearanceMode>(args[++i], true)); break;
            case "--activate-layer": actions.Add((int.Parse(args[++i]), int.Parse(args[++i]))); break;
            case "--activate": events.Add((int.Parse(args[++i]), args[++i], "A")); break;
            case "--event": events.Add((int.Parse(args[++i]), args[++i], args[++i])); break;
            case "--set":
                string name = args[++i];
                if (!values.TryGetValue(name, out var items)) values.Add(name, items = []);
                items.Add(args[++i]);
                break;
            case "--reset": reset.Add(args[++i]); break;
            case "--rich" or "--select" or "--edit" or "--preview-edit" or "--edit-selection":
                edits.Add((key,args[++i],args[++i]));
                break;
            case "--config" or "--usage" or "--zoom" or "--lang" or "--layer-name" or "--layer-title" or "--layer-org" or "--xfdf-in" or "--xfdf-out" or "--fdf-in" or "--fdf-out" or "--form-copy":
                options[key] = args[++i];
                break;
        }
    }
    if (options.Keys.Any(a => a is "--config" or "--usage" or "--zoom" or "--lang" or "--layer-name" or "--layer-title" or "--layer-org"))
        pdf.ConfigureLayers(int.Parse(options.GetValueOrDefault("--config", "0")), options.GetValueOrDefault("--usage", "View"),
            double.Parse(options.GetValueOrDefault("--zoom", "1"), System.Globalization.CultureInfo.InvariantCulture), options.GetValueOrDefault("--lang"),
            new PdfLayerUser(options.GetValueOrDefault("--layer-name"),options.GetValueOrDefault("--layer-title"),
                options.GetValueOrDefault("--layer-org")));
    foreach (var layer in layers) pdf.SetLayerVisible(layer.Index, layer.Visible);
    foreach (var (page, index) in actions)
        if (!pdf.ActivateLayerLink(page, index)) throw new ArgumentException("Expected a PDF layer action.");
    if (options.TryGetValue("--xfdf-in", out var source))
    {
        using var input = File.OpenRead(source);
        pdf.ReadXfdf(input);
    }
    if (options.TryGetValue("--fdf-in",out var fdf))
    {
        using var input = File.OpenRead(fdf);
        pdf.ReadFdf(input);
    }
    foreach (var (name, items) in values) pdf.SetFieldValues(name, items.ToArray());
    foreach (var (op,name,value) in edits)
    {
        int[] Positions() => value.Split(',',StringSplitOptions.RemoveEmptyEntries).Select(int.Parse).ToArray();
        switch (op)
        {
            case "--rich": pdf.SetFieldRichText(name,value); break;
            case "--select": pdf.SetFieldSelection(name,Positions()); break;
            case "--edit": formResults.Add(pdf.EditField(name,[value],PdfFormulas.Standard)); break;
            case "--edit-selection": formResults.Add(pdf.EditSelection(name,Positions(),PdfFormulas.Standard)); break;
            case "--preview-edit": formResults.Add(pdf.PreviewFieldEdit(name,[value],PdfFormulas.Standard)); break;
        }
    }
    foreach (var name in reset) pdf.ResetFieldValue(name);
    foreach (var (page, owner, trigger) in events)
        actionResults.Add(owner == "document" ? pdf.ApplyLocalDocumentAction(trigger, page) :
            pdf.ApplyLocalAction(page, owner == "page" ? null : int.Parse(owner), trigger));
    foreach (var (kind,number,hit) in pointer)
    {
        PdfAnnotationRef? focus = null;
        PdfPointerPosition? point = null;
        if (hit.Split(',') is [var x, var y])
        {
            point = new(double.Parse(x,System.Globalization.CultureInfo.InvariantCulture),
                double.Parse(y,System.Globalization.CultureInfo.InvariantCulture));
            var match = pdf.AnnotationAt(number,point.Value.X,point.Value.Y);
            if (match != null) focus = new(number,match.Index);
        }
        else if (hit != "-") focus = new(number,int.Parse(hit));
        pointerResults.Add(pdf.DispatchAnnotationInput(kind,focus,point));
    }
    foreach (int n in query) areas.AddRange(pdf.AnnotationAreas(n));
    if (options.TryGetValue("--fdf-out",out var target)) pdf.WriteFdfFile(target);
    if (options.TryGetValue("--form-copy",out var formPath))
    {
        using var buffer = new MemoryStream();
        pdf.WriteFormRevision(buffer);
        using var saved = File.Open(formPath,FileMode.CreateNew,FileAccess.Write);
        buffer.WriteTo(saved);
    }
    if (options.TryGetValue("--xfdf-out", out var destination))
    {
        using var data = new MemoryStream();
        pdf.WriteXfdf(data);
        using var output = File.Open(destination, FileMode.CreateNew, FileAccess.Write);
        data.WriteTo(output);
    }
}
PdfDocument OpenPdf(string path)
{
    using var recipient = Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") is { Length: > 0 } certificate
        ? X509Certificate2.CreateFromPemFile(certificate, Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM")) : null;
    using var input = File.OpenRead(path);
    if (selectedFonts != null) return PdfDocument.OpenWithFonts(input,selectedFonts,password,recipient,externalInputs);
    if (externalInputs != null) return PdfDocument.OpenWithExternalStreams(input,externalInputs,password,recipient);
    return recipient == null ? PdfDocument.Open(input,password) : PdfDocument.OpenWithCertificate(input,recipient);
}
if (args[0]=="redact-copy" && args.Length>=3)
{
    try
    {
        int dpi=144;
        var style=FreeSlate.Skia.PdfRedactionPaint.Black;
        string version="1.7";
        for (int i=3;i<args.Length;i++)
            switch (args[i])
            {
                case "--pdf20": version="2.0"; break;
                case "--overlays": style=FreeSlate.Skia.PdfRedactionPaint.Document; break;
                case "--dpi" when i+1<args.Length: dpi=int.Parse(args[++i],System.Globalization.CultureInfo.InvariantCulture); break;
                default: return 2;
            }
        using var pdf=OpenPdf(args[1]);
        using var buffer=new MemoryStream();
        int applied=FreeSlate.Skia.SkiaScene.WriteRedactedCopy(pdf,buffer,style,dpi,version);
        using var output=File.Open(args[2],FileMode.CreateNew,FileAccess.Write);
        buffer.WriteTo(output);
        Console.WriteLine(JsonSerializer.Serialize(new{Applied=applied,Pages=pdf.PageCount,Dpi=dpi,Version=version}));
        return 0;
    }
    catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or
        NotSupportedException or InvalidOperationException or ArgumentException or FormatException or ArithmeticException)
    {
        Console.Error.WriteLine(ex.GetType().Name);
        return 2;
    }
}
if (args[0] == "static-copy" && args.Length >= 3 || args[0] == "static-contract" && args.Length == 2 ||
    args[0] == "static-metadata" && (args.Length == 3 || args.Length == 4 && args[3] == "--pdf20"))
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        if (args[0] == "static-metadata") return StaticCheck.Metadata(pdf,args[2],args.Length == 4);
        if (args[0] == "static-copy") return StaticCheck.Copy(pdf,args[2],args[3..]);
        using var other = OpenPdf(args[1]);
        return StaticCheck.Contract(pdf,other);
    }
    catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or
        NotSupportedException or InvalidOperationException or ArgumentException or FormatException or
        ArithmeticException or CryptographicException or JsonException)
    {
        Console.Error.WriteLine(ex.GetType().Name);
        return 2;
    }
}
if (args[0] == "static-check" && (args.Length == 2 || args.Length == 3 && args[2] == "--navigation"))
    return StaticCheck.Run(args[1],args.Length == 3);
if (args[0] == "save-form" && args.Length >= 3)
{
    if (args.Skip(3).Any(arg => arg is "--form-copy" or "--xfdf-out" or "--fdf-out")) return 2;
    using var pdf = OpenPdf(args[1]);
    Configure(pdf);
    using var buffer = new MemoryStream();
    pdf.WriteFormRevision(buffer);
    using var saved = File.Open(args[2],FileMode.CreateNew,FileAccess.Write);
    buffer.WriteTo(saved);
    return 0;
}
if (args is ["import-action",_,_,_])
{
    using var pdf = OpenPdf(args[1]);
    return FormImport.Run(pdf,args);
}
if (args[0] == "submit" && args.Length >= 4)
{
    using var pdf = OpenPdf(args[1]);
    Configure(pdf);
    return FormSubmission.Run(pdf,args);
}
if (args is ["fdf-series",_,_,_,_] or ["fdf-advance" or "fdf-revision",_,_])
{
    using var pdf = OpenPdf(args[1]);
    return FdfHistoryCheck.Run(pdf,args,password);
}
if (args is ["fdf-hooks",_,_,_])
{
    using var pdf = OpenPdf(args[1]);
    return FdfHooks.Run(pdf,args);
}
if (args[0]=="fdf-types")
{
    Console.WriteLine(JsonSerializer.Serialize(new { PdfFdfDocument.FileExtension, PdfFdfDocument.MacFileType,
        Accepted=args[1..].Select(PdfFdfDocument.IsMediaType) }));
    return 0;
}
if (args[0] == "fdf" && args.Length >= 2)
{
    try
    {
        using var input = File.OpenRead(args[1]);
        var data = PdfFdfDocument.Open(input);
        if (args is [_,_,"--field-sha256",var fileField])
        {
            var bytes=data.ReadFieldFile(fileField);
            Console.WriteLine(Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(bytes)));
            return 0;
        }
        if (args.Length > 2) data = data.OpenEmbedded(int.Parse(args[2]),password);
        Console.WriteLine(JsonSerializer.Serialize(data));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 1; }
}
if (args[0]=="postscript" && (args.Length is 3 or 4 || args.Length==6 && args[4]=="--profile"))
{
    try
    {
        using var pdf=OpenPdf(args[1]);
        var json=new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive=true,
            Converters={new System.Text.Json.Serialization.JsonStringEnumConverter(allowIntegerValues:false)}
        };
        using var input=JsonDocument.Parse(args.Length>=4 ? File.ReadAllBytes(args[3]) : "{}"u8.ToArray());
        var root=input.RootElement;
        var options=new PdfPostScriptOptions {
            Dpi=root.TryGetProperty("Dpi",out var dpi) ? dpi.GetInt32() : 300,
            Box=root.TryGetProperty("Box",out var frame) ? frame.Deserialize<PdfPageBox>(json) : PdfPageBox.CropBox,
            SimulatePress=root.TryGetProperty("SimulatePress",out var proof) && proof.GetBoolean(),
            SpotColors=root.TryGetProperty("SpotColors",out var solids) ? solids.Deserialize<Dictionary<string,uint>>() : null,
            UseOutputIntent=root.TryGetProperty("UseOutputIntent",out var outputIntent) && outputIntent.GetBoolean(),
            DeviceProfile=args.Length==6 && args[4]=="--profile" ? new PdfColorProfile(File.ReadAllBytes(args[5])) : null
        };
        int[]? pages=root.TryGetProperty("Pages",out var list) ? list.Deserialize<int[]>() : null;
        using var token=new CancellationTokenSource();
        if (root.TryGetProperty("Cancel",out var cancel) && cancel.GetBoolean()) token.Cancel();
        using var job=new MemoryStream();
        var report=pdf.WritePostScript(job,options,pages,token.Token);
        using var output=File.Open(args[2],FileMode.CreateNew,FileAccess.Write);
        job.WriteTo(output);
        Console.WriteLine(JsonSerializer.Serialize(report,json));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 1; }
}
if (args[0]=="external-reads" && args.Length==3)
{
    int calls=0;
    try
    {
        if (!int.TryParse(args[2],out int id) || id<=0) return 2;
        var samples=JsonSerializer.Deserialize<byte[][]>(Console.OpenStandardInput());
        if (samples is not { Length:>0 and <=16 } || samples.Sum(x=>(long)x.Length)>16*1024*1024) return 2;
        var provider=PdfExternalStream.FromProvider(id,0,()=>
        {
            if (calls>=samples.Length) throw new InvalidDataException("Unexpected external read.");
            return samples[calls++];
        });
        using var input=File.OpenRead(args[1]);
        using var pdf=PdfDocument.OpenWithExternalStreams(input,[provider]);
        int onOpen=calls;
        var images=new List<byte[]>();
        for (int i=0;i<samples.Length;i++)
            images.Add(SkiaScene.Png(pdf.Scene(1),.75,512,512));
        Console.WriteLine(JsonSerializer.Serialize(new { onOpen, calls, images }));
        return 0;
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine(JsonSerializer.Serialize(new { calls, error=ex.GetType().Name }));
        return 2;
    }
}
if (args[0]=="initial-layers" && args.Length is 3 or 4)
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        var (w,h) = pdf.Size(1);
        if (Math.Ceiling(w)*Math.Ceiling(h)>80_000_000) throw new InvalidDataException("Pixel limit.");
        var preview = pdf.ReadPageWithInitialLayers(1,args.Length == 4 && args[3] == "--print");
        var png = SkiaScene.Png(preview.Scene,.75,(int)Math.Ceiling(w),(int)Math.Ceiling(h));
        using var output = File.Open(args[2],FileMode.CreateNew,FileAccess.Write);
        output.Write(png);
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0] is "refresh-reference" or "reference-view" && args.Length is >=4 and <=6)
{
    try
    {
        if (!int.TryParse(args[3],out int id)) return 2;
        string? targetVersion=null;
        if (args.Length==6 && args[0]=="refresh-reference")
        {
            if (args[5] is not ("--version=1.7" or "--version=2.0")) return 2;
            targetVersion=args[5][10..];
        }
        using var pdf = OpenPdf(args[1]);
        using var target = args.Length < 5 || args[4]=="--embedded" ? null :
            PdfDocument.Open(args[4],Environment.GetEnvironmentVariable("FREESLATE_REFERENCE_PASSWORD"));
        PdfReferenceUpdate[] links = [new(id,target)];
        using var data = new MemoryStream();
        if (args[0]=="refresh-reference")
            pdf.WriteIncrementalCopy(data,new PdfRevisionEdit { ReferencePages=links,TargetVersion=targetVersion });
        else
        {
            int number = args.Length==6 ? int.Parse(args[5]) : 1;
            var (width,height) = pdf.Size(number);
            if (Math.Ceiling(width)*Math.Ceiling(height)>80_000_000) throw new InvalidDataException("Pixel limit.");
            var result = pdf.ReadPageWithReferences(number,links);
            data.Write(SkiaScene.Png(result.Scene,.75,(int)Math.Ceiling(width),(int)Math.Ceiling(height)));
        }
        using var output = File.Open(args[2],FileMode.CreateNew,FileAccess.Write);
        data.WriteTo(output);
        JsonSerializer.Serialize(Console.OpenStandardOutput(),new { pdf.Warnings });
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0]=="font-retention" && args.Length==4)
{
    try
    {
        if (!int.TryParse(args[2],out int id)) return 2;
        using var pdf=OpenPdf(args[1]);
        using var font=File.OpenRead(args[3]);
        if (font.Length>64*1024*1024) return 2;
        byte[] bytes=new byte[checked((int)font.Length)];
        font.ReadExactly(bytes);
        Console.WriteLine(JsonSerializer.Serialize(pdf.MissingOriginalTrueTypeTables(id,bytes)));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0]=="font-metrics" && args.Length>=3)
{
    try
    {
        using var pdf=OpenPdf(args[1]);
        PdfFontDescriptorInfo? descriptor;
        if (args[2]=="--page" && args.Length is 5 or 6 && int.TryParse(args[3],out int page))
            descriptor=pdf.ReadPageFontDescriptor(page,args[4],args.Length==6?args[5]:null);
        else if (args.Length is 3 or 4 && int.TryParse(args[2],out int number))
            descriptor=pdf.ReadFontDescriptor(number,args.Length==4?args[3]:null);
        else return 2;
        JsonSerializer.Serialize(Console.OpenStandardOutput(),descriptor);
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0]=="font-name" && args.Length is 2 or 3)
{
    try
    {
        using var font=File.OpenRead(args[1]);
        if (font.Length > 64*1024*1024) return 2;
        byte[] bytes=new byte[checked((int)font.Length)];
        font.ReadExactly(bytes);
        Console.WriteLine(JsonSerializer.Serialize(PdfTrueTypeName.Choose(bytes,args.Length==3 ? args[2] : null)));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args is ["ps-font-log",_])
{
    try
    {
        using var input=Console.OpenStandardInput();
        var buffer=new byte[(4<<20)+1];
        int size=input.ReadAtLeast(buffer,buffer.Length,throwOnEndOfStream:false);
        if (size==buffer.Length) return 2;
        var log=JsonSerializer.Deserialize<PdfPostScriptFontLog>(buffer.AsSpan(0,size),
            new JsonSerializerOptions
            {
                MaxDepth=6, AllowDuplicateProperties=false, RespectRequiredConstructorParameters=true,
                UnmappedMemberHandling=System.Text.Json.Serialization.JsonUnmappedMemberHandling.Disallow
            });
        if (log==null) return 2;
        using var pdf=OpenPdf(args[1]);
        var result=pdf.AuditPostScriptFontLog(log);
        Console.WriteLine(JsonSerializer.Serialize(result));
        return result.Outcome switch { "ViolationsFound"=>1, "Incomplete"=>3, _=>0 };
    }
    catch (Exception)
    {
        Console.Error.WriteLine("Unable to verify the PostScript font log.");
        return 2;
    }
}
if (args[0] is "ps-resources" or "ps-listed" && args.Length is >=5 and <=68)
{
    try
    {
        if (!int.TryParse(args[2],out int page) || !int.TryParse(args[3],out int level)) return 2;
        using var pdf=OpenPdf(args[1]);
        if (args[0]=="ps-listed")
        {
            var selected=pdf.ReadPostScriptWithListedFonts(page,args[4..],level);
            Console.WriteLine(JsonSerializer.Serialize(new { selected.ProgramObjectNumber,selected.Bytes.Length }));
            return 0;
        }
        var references=pdf.InspectPostScriptResources(page,args[4..],level);
        JsonSerializer.Serialize(Console.OpenStandardOutput(),references);
        return 0;
    }
    catch (Exception)
    {
        Console.Error.WriteLine("Unable to inspect the requested PostScript resources.");
        return 2;
    }
}
if (args[0]=="ps-fragment" && args.Length==4)
{
    try
    {
        if (!int.TryParse(args[2],out int id) || !int.TryParse(args[3],out int level)) return 2;
        using var pdf=OpenPdf(args[1]);
        var fragment=pdf.ReadPostScriptXObject(id,level);
        JsonSerializer.Serialize(Console.OpenStandardOutput(),fragment);
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0]=="evaluate-function" && args.Length==3)
{
    try
    {
        if (!int.TryParse(args[2],out int id) || id<=0) return 2;
        using var pdf=OpenPdf(args[1]);
        var rows=JsonSerializer.Deserialize<double[][]>(Console.OpenStandardInput());
        if (rows==null) return 2;
        Console.WriteLine(JsonSerializer.Serialize(pdf.EvaluateFunction(id,rows)));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0]=="--test-compatibility-read" && args.Length>=2)
    return CompatibilityCheck.Run(args,OpenPdf);
if (args[0]=="compare-objects" && args.Length>=3)
{
    try
    {
        using var left=OpenPdf(args[1]);
        using var right=OpenPdf(args[2]);
        using var cancel=new CancellationTokenSource();
        if (args.Contains("--cancel")) cancel.Cancel();
        var pairs=JsonSerializer.Deserialize<int[][]>(Console.ReadLine() ?? "[]")!;
        if (pairs is not { Length: >0 and <=4096 } || pairs.Any(row=>row is not { Length:2 }))
            throw new InvalidDataException("Expected a JSON array of object number pairs.");
        bool external=args.Contains("--xobjects");
        var comparisons=pairs.Select(row=>external
            ? left.CompareXObjects(row[0],right,row[1],cancel.Token)
            : left.CompareObjects(row[0],right,row[1],cancel.Token)).ToArray();
        Console.WriteLine(JsonSerializer.Serialize(comparisons));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 1; }
}
if (args[0] is "fdf-pages" or "fdf-fields" or "fdf-annotations" && args.Length>=4)
{
    bool approveLocal=false;
    var authorized=new Dictionary<string,PdfDocument>(StringComparer.Ordinal);
    try
    {
        using var pdf=OpenPdf(args[1]);
        using var input=File.OpenRead(args[2]);
        var data=PdfFdfDocument.Open(input);
        using var stop=new CancellationTokenSource();
        for (int i=4;i<args.Length;i++)
        {
            if (args[i]=="--cancel") stop.Cancel();
            else if (args[0]=="fdf-fields" && args[i]=="--local-actions") approveLocal=true;
            else if (args[0]!="fdf-annotations" && args[i]=="--source" && i+2<args.Length)
            {
                string key=args[++i];
                if (authorized.ContainsKey(key)) throw new ArgumentException("Repeated FDF source key.");
                authorized.Add(key,OpenPdf(args[++i]));
            }
            else throw new ArgumentException("Expected --source file-key local.pdf");
        }
        using var recipient=Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") is { Length: >0 } path
            ? X509Certificate2.CreateFromPemFile(path,Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM")) : null;
        using var bytes=new MemoryStream();
        object result=args[0]=="fdf-annotations" ? pdf.WriteFdfAnnotationsCopy(bytes,data,password,recipient,stop.Token) :
            args[0]=="fdf-pages" ? pdf.WriteFdfPages(bytes,data,authorized,password,recipient,stop.Token) :
            pdf.WriteFdfFieldsCopy(bytes,data,authorized,approveLocal,password,recipient,stop.Token);
        using var output=File.Open(args[3],FileMode.CreateNew,FileAccess.Write);
        bytes.WriteTo(output);
        Console.WriteLine(JsonSerializer.Serialize(result));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 1; }
    finally { foreach (var item in authorized.Values) item.Dispose(); }
}
if (args[0] == "named-pages" && args.Length == 2)
{
    using var pdf = OpenPdf(args[1]);
    Console.WriteLine(JsonSerializer.Serialize(pdf.NamedPages));
    return 0;
}
if (args[0] is "replay" or "transition" && args.Length >= 4) return ActionReplay.Run(args,OpenPdf);
if (args[0] == "access" && args.Length == 2)
{
    using var pdf = OpenPdf(args[1]);
    Console.WriteLine(JsonSerializer.Serialize(PdfAccessCheck.Run(pdf)));
    return 0;
}
if (args[0]=="signature-choices" && args.Length>=4)
{
    using var pdf=OpenPdf(args[1]);
    var options=pdf.SignatureChoices(args[2]);
    Console.WriteLine(JsonSerializer.Serialize(new
    {
        Options=options, Encoding=options?.SelectEncoding(args[3],args[4..]),
        Missing=options?.EnrollmentAddress(false)?.AbsoluteUri,
        Present=options?.EnrollmentAddress(true)?.AbsoluteUri
    }));
    return 0;
}
if (args[0] == "trust") return PdfTrustCommand.Run(args, OpenPdf);
if (args[0] == "changes" && args.Length == 2)
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        string? certificate = Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM");
        using var recipient = string.IsNullOrEmpty(certificate) ? null :
            X509Certificate2.CreateFromPemFile(certificate, Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM"));
        var result = pdf.CheckSignatureChanges(password, recipient);
        Console.WriteLine(JsonSerializer.Serialize(result));
        return result.Status switch { "Forbidden" => 1, "NotVerified" => 3, _ => 0 };
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0] == "icc" && args.Length == 6)
{
    try
    {
        var input = new PdfColorProfile(File.ReadAllBytes(args[1]));
        var output = new PdfColorProfile(File.ReadAllBytes(args[2]));
        var samples = JsonSerializer.Deserialize<double[]>(File.ReadAllBytes(args[3])) ?? [];
        var result = input.ConvertTo(output,samples,args[4],bool.Parse(args[5]));
        Console.WriteLine(JsonSerializer.Serialize(new
        {
            Source = input.ColorSpace, Target = output.ColorSpace, input.Version, TargetVersion = output.Version,
            Samples = result
        }));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0]=="boundaries" && args.Length is 4 or 5)
{
    try
    {
        using var input=OpenPdf(args[1]);
        return BoundaryCommand.Run(input,args);
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0] is "plate" or "simulate")
{
    try { return PlateCommand.Run(args, OpenPdf); }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return ex is NotSupportedException ? 3 : 2; }
}
if (args[0] is "halftone" or "screen-levels")
{
    try { return HalftoneCommand.Run(args); }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return ex is NotSupportedException ? 3 : 2; }
}
if (args[0]=="deprecations") return DeprecationExercise.Run(args,password);
if (args[0]=="xfa-open" && args.Length==3) return XfaOpeningExercise.Run(args[1],args[2],password);
if (args[0]=="artwork-markup") return ArtworkMarkupExercise.Run(args,password);
if (args[0]=="artwork" && args.Length>=4) return ArtworkExercise.Run(args,OpenPdf);
if (args[0] is "model-summary" or "model-data" or "model-prc" or "model-grids" && args.Length >= 2) return ModelExercise.Run(args);
if (args[0] is "alternate" or "media-form" or "rich-media" && args.Length >= 2) return RichExercise.Run(args,OpenPdf);
if (args[0] == "media-plan" && args.Length >= 4) return MediaExercise.Run(args, OpenPdf);
if (args[0] == "extract-media")
{
    if (args.Length != 5 && !(args.Length is 6 or 8 && args[5] == "--wave") ||
        !int.TryParse(args[2], out var media) || !int.TryParse(args[3], out var asset)) return 2;
    try
    {
        using var pdf = OpenPdf(args[1]);
        var data = args.Length switch
        {
            6 => pdf.ReadSoundWave(media, asset),
            8 => pdf.ReadAudio(media, asset).Section(
                double.Parse(args[6], System.Globalization.CultureInfo.InvariantCulture),
                double.Parse(args[7], System.Globalization.CultureInfo.InvariantCulture)).ToWave(),
            _ => pdf.ReadMediaAsset(media, asset)
        };
        using var output = File.Open(args[4], FileMode.CreateNew, FileAccess.Write, FileShare.None);
        output.Write(data);
        return 0;
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine(ex.Message);
        return ex is NotSupportedException ? 3 : 2;
    }
}
if (args[0] == "compare" && args.Length == 4)
{
    var score = ImageCompare.Compare(args[1], args[2], args[3]);
    Console.WriteLine(JsonSerializer.Serialize(score));
    return 0;
}
if (args[0] == "file-refs" && args.Length is 2 or 3)
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        if (args.Length == 3 && args[2] == "--history")
            Console.WriteLine(JsonSerializer.Serialize(pdf.FileReferenceHistory(password)));
        else Console.WriteLine(JsonSerializer.Serialize(pdf.EnumerateFileReferences()));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0] == "file-coverage" && args.Length == 5)
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        var plane = PdfMarkedCoverage.Measure(pdf, int.Parse(args[2]), int.Parse(args[3]), int.Parse(args[4]));
        Console.WriteLine(JsonSerializer.Serialize(plane));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0]=="calculator" && args.Length==1) return CalculatorCommand.Run();
if (args[0]=="part-pages" && args.Length is 3 or 4)
{
    try
    {
        using var pdf=OpenPdf(args[1]);
        var path=pdf.DocumentPartPath(int.Parse(args[2]));
        var order=args.Length==4 ? args[3].Split(',',StringSplitOptions.RemoveEmptyEntries).Select(int.Parse) :
            path.Where(part=>part.Record).Select(part=>part.ObjectNumber);
        var pages=pdf.PagesForDocumentParts(order);
        var owners=path.Select(part=>part.ObjectNumber).ToHashSet();
        var associated=pdf.AssociatedFiles.Where(file=>file.Sources.Any(source=>source.Scope=="DocumentPart" &&
            source.ObjectNumber is int id && owners.Contains(id)));
        Console.WriteLine(JsonSerializer.Serialize(new{Path=path,Pages=pages,Associated=associated}));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0] == "associate-files" && args.Length>=4)
{
    using var pdf=OpenPdf(args[1]);
    return FileAssociationCheck.Write(pdf,args[2..]);
}
if (args[0] == "part-edit" && args.Length>=4)
{
    using var pdf=OpenPdf(args[1]);
    return PartEditCheck.Write(pdf,args[2..]);
}
if (args[0] == "press-opi" && args.Length>=3)
{
    using var pdf=OpenPdf(args[1]);
    return PressOpiCheck.Run(pdf,args[2..]);
}
if (args[0] == "press-traps" && args.Length>=5)
{
    using var pdf=OpenPdf(args[1]);
    return PressTrapCheck.Write(pdf,args[2..]);
}
if (args[0] == "press-condition" && args.Length>=4)
{
    using var pdf=OpenPdf(args[1]);
    return PressConditionCheck.Inspect(pdf,args[2..]);
}
if (args[0] == "web-capture" && args.Length>=2)
{
    using var pdf=OpenPdf(args[1]);
    return CaptureCheck.Inspect(pdf,args[2..]);
}
if (args[0] == "capture-keys" && args.Length == 1) return CaptureCheck.Keys();
if (args[0] == "rich-versions" && args.Length == 1)
{
    while (Console.ReadLine() is { } line)
    {
        if (JsonSerializer.Deserialize<string[]>(line) is not [var a,var b]) return 2;
        Console.WriteLine(PdfRichTextVersion.TryCompare(a,b,out int order)
            ? order.ToString(System.Globalization.CultureInfo.InvariantCulture) : "null");
    }
    return 0;
}
if (args[0] == "language-tags" && args.Length == 1)
{
    while (Console.ReadLine() is { } tag)
        Console.WriteLine(JsonSerializer.Serialize(new
        {
            Registry=FreeSlate.Pdf.PdfLanguage.RegistryDate, Valid=FreeSlate.Pdf.PdfLanguage.Valid(tag)
        }));
    return 0;
}
if (args[0] == "character-properties" && args.Length is 2 or 3)
{
    using var pdf = OpenPdf(args[1]);
    var result = pdf.ReadPage(args.Length == 3 ? int.Parse(args[2]) : 1);
    JsonSerializer.Serialize(Console.OpenStandardOutput(), result.Glyphs.Select(g => new
    {
        g.Text, g.CharacterCode, g.Font, g.FontSize
    }));
    return 0;
}
if (args[0] == "structure-layout" && args.Length is 2 or 3)
{
    using var pdf = OpenPdf(args[1]);
    return StructureCheck.Layout(pdf,args.Length == 3 ? args[2] : null);
}
if (args is ["private-filter-contract",var privateInput,var privateMode])
    return PrivateFilterCheck.Run(privateInput,privateMode);
if (args is ["--test-attachment-stream",var clearMode,var clearSource,var clearOutput])
    return ClearAttachmentCheck.Run(clearMode,clearSource,clearOutput);
if (args[0]=="stored-stream") return StoredStreamCheck.Run(args);
if (args is ["--test-stored-rollback",var rangePath]) return StoredStreamCheck.Probe(rangePath);
if (args is ["payload-privacy",var publicWrapper])
{
    try
    {
        using var pdf=OpenPdf(publicWrapper);
        return PayloadKeyCheck.Run(pdf);
    }
    catch (Exception ex) when (ex is IOException or InvalidDataException or ArgumentException or
        UnauthorizedAccessException or NotSupportedException or InvalidOperationException or JsonException or FormatException)
    {
        Console.Error.WriteLine("Unable to check wrapper or key evidence.");
        return 2;
    }
}
if (args is ["--test-payload-source",var wrappedSource,var wrappedOutput,var wrappedMode])
    return PayloadOriginCheck.Run(wrappedSource,wrappedOutput,wrappedMode);
if (args[0] == "payload-wrapper" && args.Length is >=3 and <=5 ||
    args[0] == "payload-independent" && args.Length==3)
{
    try
    {
        using var input=File.OpenRead(args[1]);
        using var result=new MemoryStream();
        if (args[0]=="payload-independent")
        {
            var receipt=PdfDocument.WriteIndependentPayloadWrapper(result,input,
                PdfPayloadSourceName.Named(Path.GetFileName(input.Name)));
            result.Position=0;
            using var wrapper=PdfDocument.Open(result);
            if (!wrapper.MatchesPayloadNameReceipt(receipt)) return 3;
        }
        else PdfDocument.WriteEncryptedPayloadWrapper(result,input,args.Length>3 ? args[3] : null,
            args.Length>4 ? args[4] : null);
        using var target=new FileStream(args[2],FileMode.CreateNew,FileAccess.Write);
        result.WriteTo(target);
        return 0;
    }
    catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or
        NotSupportedException or InvalidOperationException or ArgumentException or FormatException or ArithmeticException)
    {
        Console.Error.WriteLine(ex.GetType().Name);
        return 2;
    }
}
if (args is ["local-fonts",var inputFile,var directory,..] && args.Length is 3 or 4)
{
    if (!Directory.Exists(directory)) return 2;
    var locator = new FreeSlate.Fonts.FontLocator([directory], []);
    if (args.Length == 4)
    {
        if (args[3] != "--memory") return 2;
        var faces = new List<FreeSlate.Fonts.FontFace>();
        foreach (var family in FreeSlate.Fonts.MetricTwins.Families.SelectMany(FreeSlate.Fonts.MetricTwins.Of)
                     .Select(x => x.Family).Distinct())
            foreach (var face in locator.Faces(family))
            {
                var bytes = File.ReadAllBytes(face.Path);
                faces.Add(face with { Path = "memory-only", System = false, Embedded = new(() => null) });
                faces.Add(face with { Path = "memory-only", System = false, Embedded = new(() => bytes) });
            }
        locator = new FreeSlate.Fonts.FontLocator([], []).With(faces, embeddedFirst:true);
    }
    using var stream = File.OpenRead(inputFile);
    using var pdf = PdfDocument.OpenWithFonts(stream,locator);
    var result = pdf.ReadPage(1);
    var png = SkiaScene.Png(result.Scene, .75, 120, 90);
    Console.WriteLine(JsonSerializer.Serialize(new { pdf.Warnings, result.Text,
        Glyphs = result.Glyphs.Select(g => new { g.Id,g.X,g.Y }), Raster = Convert.ToHexString(SHA256.HashData(png)) }));
    return 0;
}
if (args is ["unicode-profile"])
{
    UnicodeProfileCheck.Run();
    return 0;
}
if (args[0] == "raster-pages" && args.Length is >= 2 and <= 4)
{
    if (args.Skip(2).Any(x=>x is not ("--pdf20" or "--object-streams")) ||
        args.Skip(2).Distinct().Count()!=args.Length-2) return 2;
    var rasters=JsonSerializer.Deserialize<PdfRasterPage[]>(Console.OpenStandardInput(),new JsonSerializerOptions
    {
        PropertyNameCaseInsensitive=true,
        UnmappedMemberHandling=System.Text.Json.Serialization.JsonUnmappedMemberHandling.Disallow
    }) ?? throw new InvalidDataException("Expected scan pages on stdin.");
    using var copy=new MemoryStream();
    PdfDocument.WriteRasterPages(copy,rasters,args.Skip(2).Contains("--object-streams"),args.Skip(2).Contains("--pdf20") ? "2.0" : "1.7");
    using var output=File.Open(args[1],FileMode.CreateNew,FileAccess.Write);
    copy.WriteTo(output);
    return 0;
}
if (args[0] == "group-colors" && args.Length is 3 or 5)
{
    using var pdf = OpenPdf(args[1]);
    if (args.Length == 5)
    {
        if (args[3] != "--output-intent") return 2;
        pdf.OutputIntentIndex = int.Parse(args[4]);
    }
    Console.WriteLine(JsonSerializer.Serialize(pdf.GroupBlendingSpaces(int.Parse(args[2]))));
    return 0;
}
if (args[0] == "marked-content" && args.Length is 2 or 3)
{
    using var pdf = OpenPdf(args[1]);
    int page = args.Length == 3 ? int.Parse(args[2]) : 1;
    Console.WriteLine(JsonSerializer.Serialize(pdf.MarkedContent(page), new JsonSerializerOptions { MaxDepth = 256 }));
    return 0;
}
if (args[0] == "file-marks" && args.Length is 2 or 3)
{
    using var pdf = OpenPdf(args[1]);
    int page = args.Length == 3 ? int.Parse(args[2]) : 1;
    Console.WriteLine(JsonSerializer.Serialize(new
    {
        Properties = pdf.MarkedProperties(page), pdf.AssociatedFiles, pdf.Attachments, pdf.Warnings
    }, new JsonSerializerOptions { MaxDepth = 256 }));
    return 0;
}
if (args[0]=="extension-order")
{
    if (args.Length!=2) return 2;
    try
    {
        var publications=JsonSerializer.Deserialize<PdfDeveloperExtension[]>(Console.OpenStandardInput(),
            new JsonSerializerOptions { AllowDuplicateProperties=false,
                UnmappedMemberHandling=System.Text.Json.Serialization.JsonUnmappedMemberHandling.Disallow });
        if (publications==null) return 2;
        Console.WriteLine(JsonSerializer.Serialize(PdfDeveloperRegistry.CheckReleaseOrder(publications,args[1])));
        return 0;
    }
    catch (Exception ex) when (ex is JsonException or ArgumentException or IOException)
    {
        Console.Error.WriteLine(ex.GetType().Name);
        return 2;
    }
}
if (args[0] is "file-specs" or "file-path" or "coordinates" or "transparency" or "fragment" or "text-areas" or "text-select")
{
    try
    {
        if (args[0] == "text-select")
            return args.Length == 4 && int.TryParse(args[2],out int selected) ? SelectionCheck.Run(OpenPdf(args[1]),selected,args[3]) : 2;
        if (args[0] == "text-areas")
        {
            if (args.Length != 5 || !int.TryParse(args[2],out int pageIndex) ||
                !int.TryParse(args[3],out int start) || !int.TryParse(args[4],out int length)) return 2;
            using var pdf = OpenPdf(args[1]);
            Console.WriteLine(JsonSerializer.Serialize(pdf.TextAreas(pageIndex,start,length)));
            return 0;
        }
        if (args[0] == "fragment")
        {
            if (args.Length < 3) return 2;
            using var pdf = OpenPdf(args[1]);
            if (args.Length == 3)
                Console.WriteLine(JsonSerializer.Serialize(pdf.ResolveFragment(args[2])));
            else if (args.Length == 4 && args[3] == "--embedded")
            {
                using var child = pdf.OpenFragmentAttachment(args[2],out var steps);
                Console.WriteLine(JsonSerializer.Serialize(new { child.PageCount, Steps = steps }));
            }
            else
            {
                if ((args.Length - 3) % 3 != 0 || args.Length > 771) return 2;
                var inputs = new List<PdfFragmentInput>();
                long remaining = 128L * 1024 * 1024;
                for (int i = 3; i < args.Length; i += 3)
                {
                    if (args[i] is not ("--fdf" or "--xfdf")) return 2;
                    using var data = File.OpenRead(args[i+2]);
                    if ((remaining -= data.Length) < 0) return 2;
                    byte[] content = new byte[checked((int)data.Length)];
                    data.ReadExactly(content);
                    inputs.Add(new PdfFragmentInput(args[i+1],content,args[i]=="--xfdf"));
                }
                var steps = pdf.ApplyFragment(args[2],inputs);
                Console.WriteLine(JsonSerializer.Serialize(new { Steps = steps, Fields = pdf.AccessRights.CanCopy ?
                    pdf.Fields.Where(f => f.Type!="Tx" || (f.Flags & 8192)==0).Select(f => new { f.Name, f.Values }) : null }));
            }
            return 0;
        }
        if (args[0] == "transparency")
        {
            if (args.Length != 3 || !int.TryParse(args[2], out int pageIndex)) return 2;
            using var pdf = OpenPdf(args[1]);
            Console.WriteLine(JsonSerializer.Serialize(pdf.PageUsesTransparency(pageIndex)));
            return 0;
        }
        if (args[0] == "coordinates")
        {
            if (args.Length != 6 || !int.TryParse(args[2], out int number)) return 2;
            using var pdf = OpenPdf(args[1]);
            double Value(int i) => double.Parse(args[i], System.Globalization.CultureInfo.InvariantCulture);
            var coordinates = pdf.PageCoordinates(number, Value(3));
            var device = coordinates.ToDevice(Value(4), Value(5));
            var user = coordinates.ToUser(device.X, device.Y);
            Console.WriteLine(JsonSerializer.Serialize(new { device.X, device.Y, UserX = user.X, UserY = user.Y }));
            return 0;
        }
        if (args[0] == "file-specs")
        {
            if (args.Length != 2 && (args.Length is not (5 or 6) || args[2]!="--candidates")) return 2;
            using var pdf = OpenPdf(args[1]);
            if (args.Length>2)
            {
                var matches=pdf.FindEmbeddingCandidates(args[3],Convert.FromHexString(args[4]),
                    args.Length==6 ? args[5] : "");
                Console.WriteLine(JsonSerializer.Serialize(matches.Select(s=>new {s.ObjectNumber,s.Generation})));
                return 0;
            }
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                Files = pdf.EnumerateFileSpecifications().Select(s => new
                {
                    s.ObjectNumber, s.Generation, s.FileSystem, s.UnicodeName, s.Description, s.Volatile,
                    s.PermanentId, s.ChangingId, s.EmbeddedKeys, s.RelatedKeys,
                    F = s.FileNameBytes == null ? null : Convert.ToHexString(s.FileNameBytes),
                    Absolute = s.LegacyPath?.Absolute,
                    Preferred = s.Path is { } selected ? Convert.ToHexString(selected.ToSpecificationBytes()) : null
                }),
                Forks = pdf.Attachments.Where(a => a.Mac?.HasResourceFork == true).Select(a => new
                {
                    a.Index, a.Mac, Hash = Convert.ToHexString(SHA256.HashData(pdf.ReadAttachmentResourceFork(a.Index)!))
                })
            }));
            return 0;
        }
        if (args.Length is not (2 or 4)) return 2;
        byte[] raw = Convert.FromHexString(args[1]);
        var path = PdfFilePath.Parse(raw);
        string? url = null;
        if (args.Length == 4)
        {
            if (args[2] == "--base") path = path.ResolveAgainst(PdfFilePath.Parse(Convert.FromHexString(args[3])));
            else if (args[2] == "--url-base") url = path.ResolveAgainst(new Uri(args[3], UriKind.Absolute)).AbsoluteUri;
            else if (args[2] is "--url17" or "--url20")
                url = path.ResolveUrlText(new Uri(args[3], UriKind.Absolute), args[2] == "--url17" ? "1.7" : "2.0");
            else if (args[2] == "--from" && Enum.TryParse<PdfPathPlatform>(args[3], out var platform))
                path = PdfFilePath.FromPlatformBytes(raw, platform);
            else return 2;
        }
        Console.WriteLine(JsonSerializer.Serialize(new
        {
            path.Absolute, Url = url, Canonical = Convert.ToHexString(path.ToSpecificationBytes()),
            Parts = Enumerable.Range(0, path.Count).Select(i => Convert.ToHexString(path[i])),
            Unix = Convert.ToHexString(path.ToPlatformBytes(PdfPathPlatform.Unix)),
            Dos = Convert.ToHexString(path.ToPlatformBytes(PdfPathPlatform.Dos)),
            Mac = Convert.ToHexString(path.ToPlatformBytes(PdfPathPlatform.Mac))
        }));
        return 0;
    }
    catch (Exception ex) when (ex is IOException or InvalidDataException or NotSupportedException or
        System.Xml.XmlException or InvalidOperationException or
        ArgumentException or FormatException or UnauthorizedAccessException or CryptographicException)
    {
        Console.Error.WriteLine(ex.Message);
        return 2;
    }
}
if (args[0] == "collection" && args.Length is 3 or 4)
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        CollectionCheck.Run(pdf, args[2], args.ElementAtOrDefault(3));
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0] == "edit-metadata" && args.Length == 4)
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        var edit = JsonSerializer.Deserialize<PdfMetadataEdit>(File.ReadAllBytes(args[3]),
            new JsonSerializerOptions { UnmappedMemberHandling = System.Text.Json.Serialization.JsonUnmappedMemberHandling.Disallow })
            ?? throw new InvalidDataException("A metadata update is required.");
        using var copy = new MemoryStream();
        pdf.WriteMetadataRevision(copy, edit);
        using var output = File.Open(args[2], FileMode.CreateNew, FileAccess.Write);
        copy.WriteTo(output);
        return 0;
    }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0] == "office-pdf" && args.Length is >= 3 and <= 6) return OfficeCheck.Run(args);
if (args[0] == "office-pdf-each" && args.Length == 3) return OfficeCheck.Each(args[1],args[2]);
if (args[0] == "archive" && args.Length is 3 or 4) return ArchiveCheck.One(args);
if (args[0] == "archive-each" && args.Length is 3 or 4) return ArchiveCheck.Each(args);
if (args[0] == "full-copy-contract" && args.Length == 2) return EditCheck.CopyContract(args[1]);
if (args[0] == "comments" && args.Length == 2) return CommentCheck.List(OpenPdf(args[1]));
if (args[0] == "links" && args.Length == 2) return LinkCheck.List(OpenPdf(args[1]));
if (args[0] == "settings" && args.Length == 2) return SettingCheck.List(OpenPdf(args[1]));
if (args[0] == "items" && args.Length >= 2) return ItemCheck.List(OpenPdf(args[1]),args[2..]);
if (args[0] == "pictures" && args.Length == 4) return ItemCheck.Pictures(OpenPdf(args[1]),int.Parse(args[2]),args[3]);
if (args[0] == "content-contract" && args.Length == 2) return ItemCheck.Contract(args[1]);
if (args[0] == "versions" && args.Length is 3 or 4) return CompareCheck.Compare(OpenPdf(args[1]),OpenPdf(args[2]),args.ElementAtOrDefault(3));
if (args[0] is "word-round" or "slides-round" && args.Length is 3 or 4) return ConvertCheck.Round(args[1],args[2],args.ElementAtOrDefault(3),args[0] == "slides-round");
if (args[0] == "word-same" && args.Length == 3) return ConvertCheck.Same(args[1],args[2]);
if (args[0] == "workbook-round" && args.Length is 3 or 4) return ConvertCheck.Workbooks(args[1],args[2],args.ElementAtOrDefault(3));
if (args[0] == "looks" && args.Length is 6 or 7) return CompareCheck.Looks(OpenPdf(args[1]),int.Parse(args[2]),OpenPdf(args[3]),int.Parse(args[4]),args[5],args.ElementAtOrDefault(6));
if (args[0] == "scans" && args.Length == 2) return ReadingCheck.Scans(OpenPdf(args[1]));
if (args[0] == "scan" && args.Length is >= 4 and <= 6) return ReadingCheck.Scan(args);
if (args[0] == "ocr" && args.Length >= 2) return ReadingCheck.Text(args);
if (args[0] == "paragraphs" && args.Length is >= 2 and <= 4) return ItemCheck.Paragraphs(args);
if (args[0] == "paragraph-check" && args.Length is 2 or 3) return ItemCheck.Compare(args);
if (args[0] == "bookmarks" && args.Length == 2) return LinkCheck.Bookmarks(OpenPdf(args[1]));
if (args[0] == "controls" && args.Length == 2) return ControlCheck.List(OpenPdf(args[1]));
if (args[0] == "edit-contract" && args.Length == 2) return EditCheck.EditContract(args[1]);
if (args[0] == "full-copy-each" && args.Length is 3 or 4) return EditCheck.Each(args[1],args[2],args.ElementAtOrDefault(3));
if (args[0] == "edit-each" && args.Length == 4) return EditCheck.EditEach(args[1],args[2],args[3]);
if (args[0] is "full-copy" or "word" or "workbook" or "slides" && args.Length is 3 or 4 || args[0] == "edit" && args.Length == 4)
{
    try
    {
        return args[0] == "edit" ? EditCheck.Edit(args[1],args[2],args[3],snapshot) :
            args[0] is "word" or "workbook" or "slides" ? ConvertCheck.Convert(args[1],args[2],args.ElementAtOrDefault(3),snapshot,args[0]) :
            EditCheck.FullCopy(args[1],args[2],args.ElementAtOrDefault(3),snapshot);
    }
    catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or
        NotSupportedException or ArgumentException or CryptographicException or JsonException or InvalidOperationException)
    {
        Console.Error.WriteLine($"{ex.GetType().Name}: {ex.Message}");
        return 2;
    }
}
if (args[0] == "amend" && args.Length == 4 || args[0] == "amend-contract" && args.Length == 2)
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        if (args[0] == "amend") return IncrementalCheck.Amend(pdf,args[2],args[3],snapshot);
        using var other = OpenPdf(args[1]);
        return IncrementalCheck.Contract(pdf,other);
    }
    catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or
        NotSupportedException or InvalidOperationException or ArgumentException or FormatException or
        ArithmeticException or CryptographicException or JsonException or System.Xml.XmlException or KeyNotFoundException)
    {
        Console.Error.WriteLine(ex.GetType().Name);
        return 2;
    }
}
if (args[0] == "rotate")
{
    if (args.Length < 5 || args.Length % 2 == 0) return 2;
    var rotations = new Dictionary<int, int>();
    for (int i = 3; i < args.Length; i += 2)
        if (!int.TryParse(args[i], out int page) || !int.TryParse(args[i + 1], out int angle) ||
            !rotations.TryAdd(page, angle)) return 2;
    try
    {
        using var pdf = OpenPdf(args[1]);
        using var copy = new MemoryStream();
        pdf.WritePageRotations(copy, rotations);
        using var output = File.Open(args[2], FileMode.CreateNew, FileAccess.Write, FileShare.None);
        copy.WriteTo(output);
        return 0;
    }
    catch (Exception ex) when (ex is IOException or InvalidDataException or NotSupportedException or
        ArgumentException or UnauthorizedAccessException or CryptographicException or System.Xml.XmlException)
    {
        Console.Error.WriteLine(ex.Message);
        return 2;
    }
}
if (args[0] is "history" or "extract-revision")
{
    bool extract = args[0] == "extract-revision";
    bool validate = args.Length == 3 && args[2] == "--validate";
    if (extract ? args.Length != 4 : args.Length != 2 && !validate) return 2;
    try
    {
        using var recipient = Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") is { Length: > 0 } cert
            ? X509Certificate2.CreateFromPemFile(cert, Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM")) : null;
        using var input = File.OpenRead(args[1]);
        using var pdf = recipient == null ? PdfDocument.Open(input, password) : PdfDocument.OpenWithCertificate(input, recipient);
        if (extract)
        {
            if (!int.TryParse(args[2], out var number) || number < 1 || number > pdf.Revisions.Count) return 2;
            if (pdf.Revisions[number - 1].ByteLength == null) return 3;
            using var output = File.Open(args[3], FileMode.CreateNew, FileAccess.Write, FileShare.None);
            pdf.WriteRevision(number, output);
            return 0;
        }
        bool incomplete = pdf.Revisions.Count == 0, errors = false;
        long remaining = 512L << 20;
        var reports = new List<PdfValidationReport?>();
        var changes = new List<int>();
        string? highestVersion = null;
        foreach (var revision in pdf.Revisions)
        {
            if (revision.ByteLength == null) incomplete = true;
            if (!validate) continue;
            bool latest = revision.Number == pdf.Revisions.Count;
            long? bytes = latest ? input.Length : revision.ByteLength + (long)pdf.HeaderByteOffset;
            if (bytes is not long length || length > remaining)
            {
                reports.Add(null);
                incomplete = true;
                continue;
            }
            remaining -= length;
            // Validate the entire input on the last save, including any bytes after %%EOF.
            input.Position = 0;
            var report = !latest ? pdf.ValidateRevision(revision.Number, password, recipient)
                : recipient == null ? PdfDocument.Validate(input, password)
                : PdfDocument.ValidateWithCertificate(input, recipient);
            reports.Add(report);
            errors |= report.Outcome == "ViolationsFound";
            incomplete |= !report.Completed;
            if (report.EffectiveVersion is not { } version) continue;
            if (string.CompareOrdinal(version, highestVersion) < 0)
            {
                changes.Add(revision.Number);
                errors = true;
            }
            else highestVersion = version;
        }
        Console.WriteLine(JsonSerializer.Serialize(new { pdf.HeaderByteOffset, pdf.Revisions, Validations = validate ? reports : null,
            VersionDowngrades = validate ? changes : null, Incomplete = incomplete }));
        return errors ? 1 : incomplete ? 3 : 0;
    }
    catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or NotSupportedException or CryptographicException)
    {
        Console.Error.WriteLine(ex.Message);
        return ex is PdfPasswordException or NotSupportedException ? 3 : 2;
    }
}
if (args[0] == "scan" && args.Length >= 2)
{
    var seen = new HashSet<string>();
    int failures = 0;
    foreach (var path in Directory.EnumerateFiles(args[1], "*.pdf", SearchOption.AllDirectories).Order(StringComparer.Ordinal))
    {
        var relative = Path.GetRelativePath(args[1], path);
        var clock = Stopwatch.StartNew();
        int count = 0, pages = 0, glyphs = 0;
        var hash = "";
        double first = 0;
        try
        {
            using (var input = File.OpenRead(path)) hash = Convert.ToHexString(SHA256.HashData(input));
            if (!seen.Add(hash)) continue;
            using var pdf = OpenPdf(path);
            count = pdf.PageCount;
            var stats = new SkiaStatistics();
            for (int n = 1; n <= count; n++)
            {
                var result = pdf.DisplayPage(n);
                if (args.Contains("--draw"))
                {
                    using var target = SKSurface.Create(new SKImageInfo(256, 256));
                    target.Canvas.Scale((float)(192 / Math.Max(result.Scene.Width, result.Scene.Height)));
                    SkiaScene.Draw(result.Scene, target.Canvas, stats);
                }
                glyphs += result.Glyphs.Count;
                pages++;
                if (n == 1) first = clock.Elapsed.TotalMilliseconds;
            }
            Console.WriteLine(JsonSerializer.Serialize(new { relative, hash, count, pages, glyphs, pdf.Version, pdf.Warnings,
                stats.Pictures, first, ms = clock.Elapsed.TotalMilliseconds }));
        }
        catch (Exception ex)
        {
            failures++;
            Console.WriteLine(JsonSerializer.Serialize(new { relative, hash, count, pages, error = ex.ToString() }));
        }
    }
    return failures == 0 && seen.Count != 0 ? 0 : 1;
}
if (args[0] == "search" && args.Length >= 3)
{
    using var pdf = OpenPdf(args[1]);
    foreach (var hit in pdf.FindText(args[2], args.Skip(3).Contains("--case"), args.Skip(3).Contains("--logical")))
        Console.WriteLine(JsonSerializer.Serialize(hit));
    return 0;
}
if (args[0] == "page-labels" && args.Length is 2 or 5)
{
    using var pdf = OpenPdf(args[1]);
    int first = args.Length == 5 ? int.Parse(args[2],System.Globalization.CultureInfo.InvariantCulture) : 1;
    int last = args.Length == 5 ? first : pdf.PageCount;
    for (int i=first; i<=last; i++)
    {
        var label = pdf.ReadPageLabel(i);
        var offset = args.Length == 5 ? System.Numerics.BigInteger.Parse(args[3],System.Globalization.CultureInfo.InvariantCulture) : 0;
        var text = args.Length == 5 ? label.Slice(offset,int.Parse(args[4],System.Globalization.CultureInfo.InvariantCulture)) : pdf.PageLabel(i);
        Console.WriteLine(JsonSerializer.Serialize(new { Page=i, label.Style,
            Number=label.Number.ToString(System.Globalization.CultureInfo.InvariantCulture),
            Length=label.Length.ToString(System.Globalization.CultureInfo.InvariantCulture), Text=text }));
    }
    return 0;
}
if (args[0] == "preferred-page" && (args.Length == 4 || args.Length == 5 && args[4]=="--print"))
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        var number = int.Parse(args[3],System.Globalization.CultureInfo.InvariantCulture);
        var page = pdf.ReadPreferredPage(number,args.Length==5).Scene;
        if (Math.Ceiling(page.Width)*Math.Ceiling(page.Height)>40_000_000) throw new InvalidDataException("Pixel limit.");
        var pixels = SkiaScene.Png(page,.75,(int)Math.Ceiling(page.Width),(int)Math.Ceiling(page.Height));
        using var output = File.Open(args[2],FileMode.CreateNew,FileAccess.Write);
        output.Write(pixels);
        Console.WriteLine(JsonSerializer.Serialize(new { page.Width, page.Height, pdf.PrintPreset }));
        return 0;
    }
    catch (UnauthorizedAccessException) { return 3; }
    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
}
if (args[0] == "print-copy" && (args.Length == 3 || args.Length == 4 && args[3] is "--settings" or "--sheets"))
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        using var buffer = new MemoryStream();
        if (args.Length==4 && args[3]=="--sheets")
        {
            var sheetOptions=new JsonSerializerOptions
            {
                Converters={new System.Text.Json.Serialization.JsonStringEnumConverter<PdfPageBox>(allowIntegerValues:false)}
            };
            pdf.WritePrintSheets(buffer,JsonSerializer.Deserialize<PdfPrintSheet[]>(Console.ReadLine() ?? "",sheetOptions)
                ?? throw new JsonException("Missing print sheet layout."));
        }
        else
        {
            var settings = args.Length == 3 ? null :
                JsonSerializer.Deserialize<PdfPrintSettings>(Console.ReadLine() ?? "")
                ?? throw new JsonException("Missing print settings.");
            pdf.WritePrintCopy(buffer,settings);
        }
        using var output = File.Open(args[2], FileMode.CreateNew, FileAccess.Write);
        buffer.WriteTo(output);
        return 0;
    }
    catch (UnauthorizedAccessException) { return 3; }
    catch (IOException) { return 2; }
    catch (Exception ex) when (ex is ArgumentException or JsonException or InvalidDataException or NotSupportedException)
    {
        Console.Error.WriteLine(ex.Message);
        return 2;
    }
}
if (args[0] == "requirements" && args.Length == 2)
{
    using var pdf = OpenPdf(args[1]);
    Console.WriteLine(JsonSerializer.Serialize(pdf.RequirementAssessment));
    return pdf.RequirementAssessment.CanPresent ? 0 : 3;
}
if (args[0] == "embedded-check" && args.Length >= 2)
{
    var limits = new PdfEmbeddedDocumentLimits();
    int? index = null;
    string? passwordPath = null;
    for (int i = 2; i < args.Length; i += 2)
    {
        if (i + 1 == args.Length) return 2;
        if (args[i] == "--password-for")
        {
            passwordPath = args[i + 1];
            if (passwordPath.Split('.').Any(x => !int.TryParse(x,out int value) || value < 0 ||
                value.ToString() != x)) return 2;
            continue;
        }
        if (!int.TryParse(args[i + 1],out int amount)) return 2;
        switch (args[i])
        {
            case "--depth": limits = limits with { MaxDepth = amount }; break;
            case "--files": limits = limits with { MaxFiles = amount }; break;
            case "--bytes": limits = limits with { MaxBytes = amount }; break;
            case "--index": index = amount; break;
            default: return 2;
        }
    }
    try
    {
        using var pdf = OpenPdf(args[1]);
        var result = pdf.ValidateEmbeddedDocuments(limits,index,path =>
            passwordPath == string.Join(".",path) ?
                new() { Password = Environment.GetEnvironmentVariable("FREESLATE_PDF_EMBEDDED_PASSWORD") } : null);
        Console.WriteLine(JsonSerializer.Serialize(result));
        return result.Outcome == "ViolationsFound" ? 1 : result.Completed ? 0 : 3;
    }
    catch (ArgumentOutOfRangeException) { return 2; }
    catch (UnauthorizedAccessException) { Console.Error.WriteLine("Embedded document access denied."); return 3; }
}
if (args[0] == "attachment-access" && args.Length == 2)
{
    using var pdf = PdfDocument.Open(args[1], password);
    using var recipient = Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") is { } cert
        ? X509Certificate2.CreateFromPemFile(cert, Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM")) : null;
    string? Digest(int index, X509Certificate2? credential)
    {
        try
        {
            var bytes = credential == null ? pdf.ReadAttachment(index) : pdf.ReadAttachment(index, credential);
            return Convert.ToHexString(SHA256.HashData(bytes));
        }
        catch (UnauthorizedAccessException) { return null; }
    }
    Console.WriteLine(JsonSerializer.Serialize(pdf.Attachments.Select(item => new
    {
        item.Name, item.RequiresRecipient, Initial = Digest(item.Index, null),
        Requested = Digest(item.Index, recipient), After = Digest(item.Index, null)
    })));
    return 0;
}
if (args[0] == "--test-signature-write") return SignatureWriteCheck.Run(args,password);
if (args[0] == "--test-validation-data-write") return ValidationDataWriteCheck.Run(args,password);
if (args[0] == "linear-copy") return LinearCopyCommand.Run(args,password);
if (args[0] == "revised-session" && args.Length >= 4) return LinearUpdateCheck.Run(args,password);
if (args[0] == "preview-session" && args.Length >= 4) return LinearSessionCommand.Run(args,password);
if (args[0] == "hints" && args.Length == 2)
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        var tables = pdf.ReadLinearizationHints();
        if (tables == null) return 3;
        Console.WriteLine(JsonSerializer.Serialize(tables));
        return 0;
    }
    catch (Exception ex) when (ex is InvalidDataException or OverflowException or NotSupportedException)
    {
        Console.Error.WriteLine(ex.Message);
        return 1;
    }
}
if (args[0] == "preview" && args.Length is 3 or 4)
{
    using var input = File.OpenRead(args[1]);
    var preview = args.Length == 3 ? PdfDocument.TryReadLinearizedPage(input, password)
        : PdfDocument.TryReadLinearizedPage(input, int.Parse(args[3]), password);
    if (input.Position != 0) throw new InvalidOperationException("Preview changed input position.");
    if (preview == null) return 3;
    var page = preview.Page;
    if (Math.Ceiling(page.Scene.Width) * Math.Ceiling(page.Scene.Height) > 80_000_000)
        throw new InvalidDataException("Pixel limit.");
    var png = SkiaScene.Png(page.Scene, .75, (int)Math.Ceiling(page.Scene.Width), (int)Math.Ceiling(page.Scene.Height));
    using var output = File.Open(args[2], FileMode.CreateNew, FileAccess.Write);
    output.Write(png);
    Console.WriteLine(JsonSerializer.Serialize(new { preview.Header, preview.BytesRead, page.Text, page.Scene.Number, preview.Warnings }));
    return 0;
}
if (args[0] is "payload-name-audit" or "--test-payload-name-receipt") return PayloadNameAuditCheck.Run(args);
PdfNameRegistrations? registeredNames=null;
if (args is ["validate",_, "--registered-names",_] or ["validate-with-options",_,_,..,"--registered-names",_])
{
    string registrationPath = args[^1];
    try { registeredNames=PdfRegistrationInput.Read(registrationPath); }
    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException or
        JsonException or ArgumentException)
    {
        Console.Error.WriteLine("Unable to read the supplied PDF name registrations.");
        return 2;
    }
    args=args[..^2];
}
if (args[0] == "validate-with-options")
    return DiagnosticCheck.Run(args,password,registeredNames,externalInputs);
if (args[0] == "validate" && args.Length == 2)
{
    using var recipient = Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") is { Length: > 0 } cert
        ? X509Certificate2.CreateFromPemFile(cert, Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM")) : null;
    PdfValidationReport Check(Stream input) => registeredNames != null
        ? PdfDocument.ValidateWithRegisteredNames(input,registeredNames,password,recipient,externalStreams:externalInputs)
        : externalInputs != null
        ? PdfDocument.ValidateWithExternalStreams(input,externalInputs,password,recipient) : recipient != null
        ? PdfDocument.ValidateWithCertificate(input, recipient) : PdfDocument.Validate(input, password);
    int Status(PdfValidationReport report) => report.Outcome switch { "ViolationsFound" => 1, "Incomplete" => 3, _ => 0 };
    try
    {
        if (!Directory.Exists(args[1]))
        {
            using var stream = File.OpenRead(args[1]);
            var report = Check(stream);
            Console.WriteLine(JsonSerializer.Serialize(report));
            return Status(report);
        }
        var seen = new HashSet<string>();
        bool errors = false, incomplete = false, failed = false;
        var options = new EnumerationOptions
        {
            RecurseSubdirectories = true, AttributesToSkip = FileAttributes.ReparsePoint,
            IgnoreInaccessible = false, MatchCasing = MatchCasing.CaseInsensitive
        };
        foreach (var path in Directory.EnumerateFiles(args[1], "*.pdf", options).Order(StringComparer.Ordinal))
        {
            var relative = Path.GetRelativePath(args[1], path);
            try
            {
                using var input = File.OpenRead(path);
                var hash = Convert.ToHexString(SHA256.HashData(input));
                if (!seen.Add(hash)) continue;
                input.Position = 0;
                var report = Check(input);
                errors |= Status(report) == 1;
                incomplete |= !report.Completed;
                Console.WriteLine(JsonSerializer.Serialize(new { relative, hash, report }));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                failed = true;
                Console.WriteLine(JsonSerializer.Serialize(new { relative, error = ex.Message }));
            }
        }
        return failed || seen.Count == 0 ? 2 : errors ? 1 : incomplete ? 3 : 0;
    }
    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
    {
        Console.Error.WriteLine(ex.Message);
        return 2;
    }
}
if (args[0] == "navigation-audit" && args.Length == 2)
{
    using var pdf = OpenPdf(args[1]);
    if (!pdf.AccessRights.CanCopy) throw new UnauthorizedAccessException("PDF permissions prohibit metadata extraction.");
    var outlines = pdf.Bookmarks.Select(b => new[] { b.Level+1,b.Page ?? -1 }).ToArray();
    var links = new List<int[]>();
    for (int n=1;n<=pdf.PageCount;n++)
        foreach (var a in pdf.LinkTargets(n)) links.Add([n,a]);
    Console.WriteLine(JsonSerializer.Serialize(new { outlines,links }));
    return 0;
}
if (args[0] == "structure-audit" && args.Length is 2 or 3)
{
    using var pdf = OpenPdf(args[1]);
    using var order = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
    using var reverse = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
    int elements = 0, sequences = 0, objects = 0, ids = 0, parents = 0, unresolved = 0;
    void Entry(string row) => order.AppendData(Encoding.UTF8.GetBytes(row+"\n"));
    var path = new Stack<int>();
    foreach (var position in pdf.StructurePreorder())
    {
        while (path.Count > position.Depth) { path.Pop(); Entry("end"); }
        var node = position.Element;
        int parent = path.Count == 0 ? -1 : path.Peek();
        if (node.MarkedContentId is int mcid)
        {
            sequences++;
            Entry($"M {parent} {node.Page ?? -1} {node.StreamObjectNumber ?? -1} {mcid}");
            continue;
        }
        if (node.ObjectReference is { } target)
        {
            objects++;
            Entry($"O {parent} {node.Page ?? -1} {target.ObjectNumber} {target.Generation}");
            continue;
        }
        int id = node.ObjectNumber ?? -1;
        elements++;
        Entry($"E {parent} {id} {node.IdHex ?? "-"}");
        if (node.IdHex is { } hex)
        {
            ids++;
            if (!ReferenceEquals(pdf.StructureElementById(Convert.FromHexString(hex)),node)) unresolved++;
        }
        path.Push(id);
    }
    while (path.TryPop(out _)) Entry("end");
    foreach (var association in pdf.StructureParents.OrderBy(x => x.Key).ThenBy(x => x.MarkedContentId))
    {
        int key = association.Key;
        int? mcid = association.MarkedContentId;
        parents++;
        if (pdf.StructureParent(key,mcid)?.ObjectNumber != association.ParentObjectNumber) unresolved++;
        reverse.AppendData(Encoding.UTF8.GetBytes($"{key} {mcid ?? -1} {association.ParentObjectNumber ?? -1}\n"));
    }
    var pages = new List<string>();
    if (args.Length == 3 && args[2] == "--reading")
        for (int page = 1; page <= pdf.PageCount; page++)
            pages.Add(Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(
                pdf.LogicalText(page).ReplaceLineEndings("\n")))));
    Console.WriteLine(JsonSerializer.Serialize(new
    {
        elements,sequences,objects,ids,parents,unresolved,
        order=Convert.ToHexString(order.GetHashAndReset()),reverse=Convert.ToHexString(reverse.GetHashAndReset()),pages
    }));
    return unresolved == 0 ? 0 : 1;
}

if (args[0] == "metadata" && args.Length >= 2)
{
    using var pdf = OpenPdf(args[1]);
    var sources = pdf.MetadataSources;
    int index = args.Length > 2 && int.TryParse(args[2], out var position) ? position : -1;
    Console.WriteLine(JsonSerializer.Serialize(new
    {
        pdf.Version, pdf.Title, pdf.Author, pdf.Creator, pdf.Subject, pdf.Producer, pdf.Keywords, pdf.MetadataChoices,
        Pieces = pdf.AccessRights.CanCopy ? pdf.PagePieces : null,
        Sources = sources, Graph = index < 0 ? null : pdf.ReadXmp(index),
        Digest = index < 0 ? null : Convert.ToHexString(SHA256.HashData(pdf.ReadMetadata(index)))
    }, new JsonSerializerOptions { MaxDepth = 256 }));
    return 0;
}
if (args[0] is "comments" or "measure" or "measure-path" or "geo-position" or "map-page" or "map-host-check" or "registration" && args.Length >= 3)
{
    try
    {
        using var pdf = OpenPdf(args[1]);
        var culture = System.Globalization.CultureInfo.InvariantCulture;
        int n = int.Parse(args[2],culture);
        double Value(int i) => double.Parse(args[i],culture);
        if (args[0] == "comments" && args.Length == 3)
            Console.WriteLine(JsonSerializer.Serialize(pdf.CommentThreads(n)));
        else if (args[0] == "measure" && args.Length >= 7 && (args.Length-3)%4 == 0)
        {
            for (int i=3;i<args.Length;i+=4)
                Console.WriteLine(JsonSerializer.Serialize(pdf.MeasurePage(n,Value(i),Value(i+1),Value(i+2),Value(i+3))));
        }
        else if (args[0]=="measure-path" && args.Length>=8 && args.Length%2==0 && args[3] is "open" or "closed")
        {
            var points=new (double X,double Y)[(args.Length-4)/2];
            for (int i=0;i<points.Length;i++) points[i]=(Value(4+i*2),Value(5+i*2));
            Console.WriteLine(JsonSerializer.Serialize(pdf.MeasurePath(n,points,args[3]=="closed")));
        }
        else if (args[0]=="map-host-check" && args.Length>=5 && (args.Length-3)%2==0)
        {
            for (int i=3;i<args.Length;i+=2) MapExercise.Verify(pdf,n,Value(i),Value(i+1));
        }
        else if (args[0] == "map-page" && args.Length >= 5 && (args.Length-3)%2 == 0)
        {
            for (int i=3;i<args.Length;i+=2)
                Console.WriteLine(JsonSerializer.Serialize(pdf.MapPosition(n,Value(i),Value(i+1))));
        }
        else if (args[0] == "registration" && args.Length is 3 or 4)
            Console.WriteLine(JsonSerializer.Serialize(args.Length == 3 ? pdf.MapRegistration(n) :
                pdf.PageMapRegistration(n,int.Parse(args[3],culture))));
        else if (args[0] == "geo-position" && args.Length is 5 or 6)
        {
            var map = pdf.MapRegistration(n);
            Console.WriteLine(JsonSerializer.Serialize(map?.Locate(Value(3),Value(4),args.Length == 6 ? Value(5) : 0)));
        }
        else return 2;
        return 0;
    }
    catch (Exception ex) when (ex is UnauthorizedAccessException or InvalidDataException or ArgumentException or
        FormatException or OverflowException or NotSupportedException)
    {
        Console.Error.WriteLine(ex.Message);
        return 1;
    }
}
if (args[0] == "inspect" && args.Length >= 2)
{
    using var pdf = OpenPdf(args[1]);
    if (!pdf.RequirementAssessment.CanPresent)
    {
        Console.Error.WriteLine("Document requirements exceed the supported presentation penalty.");
        return 1;
    }
    int number = args.Length > 2 && int.TryParse(args[2], out var pageNumber) ? pageNumber : 1;
    Configure(pdf);
    var page = pdf.ReadPage(number);
    int panel = Array.IndexOf(args,"--visible-pages");
    // Allow room in the JSON depth budget for child arrays and attributes.
    // The flat representation retains every node and edge of very deep trees.
    const int previewDepth = 96;
    bool truncated = pdf.StructurePreorder().Any(position => position.Depth > previewDepth);
    static IReadOnlyList<PdfStructureElement> Preview(IReadOnlyList<PdfStructureElement> nodes,int remaining) =>
        nodes.Select(node => node.Children.Count == 0 ? node :
            node with { Children = remaining == 0 ? [] : Preview(node.Children,remaining-1) }).ToArray();
    var visible = panel < 0 ? new[] {number} : args[panel+1].Split(',').Select(int.Parse).ToArray();
    Console.WriteLine(JsonSerializer.Serialize(new
    {
        pdf.Version, pdf.Title, pdf.Author, pdf.Subject, pdf.Language, pdf.CatalogLanguage, pdf.Producer, pdf.Creator, pdf.PageCount, pdf.Linearization, pdf.HeaderByteOffset, pdf.Revisions,
        pdf.Layers, pdf.Fields, pdf.FormSignatureFlags, pdf.HasXfa, pdf.XfaPackets, pdf.XfaValues, pdf.IsTagged, pdf.MarkInformation,
        Structure = truncated ? Preview(pdf.Structure,previewDepth) : pdf.Structure,
        StructureTruncated = truncated,
        FlatStructure = truncated ? pdf.StructurePreorder().Select(position =>
            position with { Element = position.Element with { Children = [] } }) : null,
        pdf.StructureNamespaces, pdf.StructureParents, pdf.AssociatedFiles, pdf.Collection, Thumbnail = pdf.PageThumbnail(number),
        pdf.Keywords, pdf.CreationDate, pdf.ModificationDate, pdf.DeveloperExtensions,
        pdf.MetadataProperties, pdf.DocumentInfo, pdf.Created, pdf.Modified,
        InfoTitleLanguages = pdf.DocumentInfoLanguages("Title"),
        LocalizedTitle = pdf.XmpValue("http://purl.org/dc/elements/1.1/", "title", pdf.Language),
        pdf.ActiveLayerConfiguration, LayerPanel = pdf.LayerPanel(visible),
        PrintFieldPages = args.Contains("--assistive") ? pdf.PrintFieldPages : null,
        AssistiveContent = args.Contains("--assistive") ? pdf.AccessibilityContent(number,args.Contains("--expand")) : null,
        ExpandedLogicalText = args.Contains("--expand") ? pdf.LogicalText(number, expandAbbreviations: true) : null,
        pdf.UsesXfaLayout, pdf.LayerConfigurations, pdf.NamedDestinations, OpenAction = ActionReplay.Describe(pdf.OpenAction),
        PageActions = pdf.PageActions(number).Select(ActionReplay.Describe),
        DocumentActions = pdf.DocumentActions.Select(ActionReplay.Describe), FormResults = formResults, ActionResults = actionResults, Pointer = pointerResults, Areas = areas, pdf.AnnotationVisibilityChanges,
        pdf.VersionCompatibility, pdf.Requirements, pdf.RequirementAssessment, pdf.AccessRights, pdf.DocumentIntegrity, pdf.DocumentSecurityStore, pdf.SignatureRestrictions, pdf.LegalAttestation, EditableFields = pdf.Fields.Where(f => pdf.CanFillField(f.Name)).Select(f => f.Name), pdf.Bookmarks, pdf.Signatures, pdf.Media, page.Text, page.MarkedContent,
        pdf.ViewerPreferences, pdf.Articles, pdf.DocumentParts, PageTransition = pdf.PageTransition(number),
        AnnotationModifications = pdf.AnnotationModifications(number),
        TrapNetworks = pdf.TrapNetworks(number), PrinterMarks = pdf.PrinterMarks(number),
        OutputIntents = pdf.OutputIntents(number),
        IccVersion = PdfColorProfile.RequiredVersion(pdf.Version == "2.0" ? "2.0" : "1.7"),
        LogicalText = pdf.LogicalText(number), Page = pdf.PageInfo(number),
        Attachments = pdf.Attachments.Select(a => new { Info = a,
            Hash = a.RequiresRecipient || a.MediaOnly ? null : Convert.ToHexString(SHA256.HashData(pdf.ReadAttachment(a.Index))),
            Verification = a.RequiresRecipient || a.MediaOnly ? null : pdf.VerifyAttachment(a.Index),
            Thumbnail = a.HasThumbnail && !a.MediaOnly ? pdf.AttachmentThumbnail(a.Index) : null }),
        pdf.Warnings
    }, new JsonSerializerOptions { MaxDepth = 256 }));
    return 0;
}
if (args[0] != "render" || args.Length < 3) return 2;
try
{
    var clock = Stopwatch.StartNew();
    using var pdf = OpenPdf(args[1]);
    Configure(pdf);
    if (!pdf.AccessRights.CanCopy)
    {
        if (!args.Contains("--check-view") || args.Any(a => a is "--export" or "--pdf20" or "--navigation"))
            throw new UnauthorizedAccessException("PDF permissions prohibit content extraction.");
        // Check an in-memory view without emitting a page, vector scene, HTML or text.
        int n = args.Length > 4 && int.TryParse(args[4], out int requested) ? requested : 1;
        var scene = pdf.DisplayPage(n).Scene;
        if (scene.Width <= 0 || scene.Height <= 0) throw new InvalidDataException("Page dimensions.");
        double scale = Math.Min(1, 1024 / Math.Max(scene.Width, scene.Height));
        int width = (int)Math.Ceiling(scene.Width * scale), height = (int)Math.Ceiling(scene.Height * scale);
        using var view = SKBitmap.Decode(SkiaScene.Png(scene, .75 * scale, width, height));
        var sample = view.GetPixel(width / 2, height / 2);
        Console.WriteLine(JsonSerializer.Serialize(new { pdf.PageCount, pdf.Version, pdf.Title, pdf.Author,
            pdf.Permissions, pdf.AccessRights, pdf.Warnings, DisplaySample = new int[] { sample.Red, sample.Green, sample.Blue } }));
        return 0;
    }
    var dir = snapshot==null ? Directory.CreateDirectory(args[2]).FullName : null;
    int dpi = args.Length > 3 && int.TryParse(args[3], out int resolution) ? resolution : 96;
    if (dpi is > 144 and <= 2400) pdf.ShadingDpi = dpi;
    int? page = args.Length > 4 && int.TryParse(args[4], out int number) ? number : null;
    var scenes = new List<PageScene>();
    var stats = new SkiaStatistics();
    double first = 0;
    for (int n = page ?? 1; n <= (page ?? pdf.PageCount); n++)
    {
        var (w, h) = pdf.Size(n);
        if (dpi is < 1 or > 2400 || Math.Ceiling(w * dpi / 72) * Math.Ceiling(h * dpi / 72) > 80_000_000)
            throw new InvalidDataException("Pixel limit.");
        if (snapshot!=null && Math.Ceiling(w)*Math.Ceiling(h)>2_000_000) return int.MinValue;
        var result = pdf.ReadPage(n);
        // Compute dimensions in points before rounding. A float CSS width converted back
        // to points can otherwise add a whole column at 72 dpi.
        var png = args.Contains("--scan") ? result.DevicePng(dpi, stats) :
            SkiaScene.Png(result.Scene, dpi / 96.0, (int)Math.Ceiling(w * dpi / 72),
            (int)Math.Ceiling(h * dpi / 72), statistics: stats);
        if (first == 0) first = clock.Elapsed.TotalMilliseconds;
        string description = JsonSerializer.Serialize(new { w, h, result.Text,
            Glyphs = result.Glyphs.Select(g => new { g.Text,g.Id,g.X,g.Y,g.CharacterCode,g.CodeLength,UnicodeSource=g.UnicodeSource.ToString() }),
            result.Annotations });
        string html = PdfConverter.ToHtml(pdf, n, PdfContentBounds.Measure);
        if (snapshot!=null)
        {
            if ((long)description.Length+html.Length>16_777_216) return int.MinValue;
            snapshot.Png=png;
            snapshot.Json=Encoding.UTF8.GetBytes(description);
            snapshot.Html=Encoding.UTF8.GetBytes(html);
            continue;
        }
        string prefix = Path.Combine(dir!, $"page-{n}");
        File.WriteAllBytes(prefix + ".png", png);
        File.WriteAllText(prefix + ".json", description);
        File.WriteAllText(prefix + ".html", html);
        if (args.Contains("--export") || args.Contains("--pdf20") || args.Contains("--navigation")) scenes.Add(result.Scene);
    }
    if (scenes.Count > 0)
    {
        if (!pdf.AccessRights.CanCopy) throw new UnauthorizedAccessException("PDF permissions prohibit content extraction.");
        using var output = File.Create(Path.Combine(dir!, "export.pdf"));
        SkiaScene.Pdf(scenes, output, pdfVersion: args.Contains("--pdf20") ? "2.0" : null,
            navigation: args.Contains("--navigation") ? pdf : null);
    }
    Console.WriteLine(JsonSerializer.Serialize(new { pdf.PageCount, pdf.Version, pdf.Title, pdf.Author, pdf.Bookmarks,
        pdf.Permissions, pdf.AccessRights, pdf.Warnings, Pointer = pointerResults, Areas = areas, stats.Pictures, first, ms = clock.Elapsed.TotalMilliseconds,
        peak = Process.GetCurrentProcess().PeakWorkingSet64 }));
    return 0;
}
catch (Exception ex)
{
    Console.Error.WriteLine(ex);
    return 1;
}
}
