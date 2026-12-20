using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A possible resource reference at a zero-based byte offset in the
/// selected decoded program. ProcedureDepth counts enclosing brace pairs.
/// Neither a lexical match nor a missing match proves a runtime lookup.</summary>
public sealed record PdfPostScriptResourceReference(int Offset, string Operator, string Category,
    string Match, int ProcedureDepth, int? FontObjectNumber = null, string? FontSubtype = null,
    bool? DeclaredProcedureSet = null);

/// <summary>Assessment of the prohibition on other listed font types in
/// ISO 32000-1, 8.8.2. Checked covers the closed grammar. NoOtherFontKinds
/// follows from the resource inventory alone. OtherListedFont identifies
/// an unconditional lookup under standard operator bindings. Unresolved
/// indicates insufficient evidence. Offset is local to the decoded bytes.</summary>
public sealed record PdfPostScriptFontAssessment(string Status, string? Reason, int? Offset,
    int Lookups, int Conditionals);

/// <summary>Lexical findings for a single explicit resource path. No code,
/// font names, external resource keys or procedure definitions are returned.</summary>
public sealed record PdfPostScriptResourceInspection(int Page, int ObjectNumber, int ProgramObjectNumber,
    bool UsesFormSubtype, bool UsesLevel1, string Coverage, IReadOnlyList<PdfPostScriptResourceReference> References)
{
    /// <summary>Separate candidates from literal stack operations and simple
    /// definitions. Offsets can coincide with unresolved lexical reports.</summary>
    public IReadOnlyList<PdfPostScriptResourceReference> DerivedReferences { get; init; }=[];

    /// <summary>The selected bytes use the bounded grammar and each reachable
    /// findfont has only unique listed Type 1 or TrueType BaseFont targets.
    /// This neither validates the fonts nor authorizes execution.</summary>
    public bool MatchesListedFontPolicy { get; init; }

    public PdfPostScriptFontAssessment FontAssessment { get; init; }=new("Unresolved",null,null,0,0);

    public string Scope => "Static token matches and bounded font checks. No PostScript execution or runtime conformance assessment.";
}

public sealed partial class PdfDocument
{
    /// <summary>Inspect one named legacy PostScript XObject in its resource
    /// context. The first path element names a page XObject. Further elements
    /// descend through ordinary forms. Supply decoded names without a slash.
    /// Requires extraction rights. The source and print output are unchanged.</summary>
    public PdfPostScriptResourceInspection InspectPostScriptResources(int page, IReadOnlyList<string> resourcePath,
        int languageLevel, CancellationToken cancellationToken=default) =>
        ScanPostScript(page,resourcePath,languageLevel,cancellationToken).Report;

    /// <summary>Extract the selected untrusted bytes only when all font
    /// operations fit the listed-font policy. Unknown operators, computed
    /// execution, incomplete scans and non-unique lookups are refused.
    /// This is a resource filter only. Never send the result to a printer
    /// or interpreter on the strength of this check.</summary>
    public PdfPostScriptFragment ReadPostScriptWithListedFonts(int page,IReadOnlyList<string> resourcePath,
        int languageLevel,CancellationToken cancellationToken=default)
    {
        var result=ScanPostScript(page,resourcePath,languageLevel,cancellationToken);
        if (!result.Report.MatchesListedFontPolicy)
            throw new InvalidDataException("Unable to establish the listed-font policy for this PostScript resource.");
        return result.Fragment;
    }

    (PdfPostScriptResourceInspection Report,PdfPostScriptFragment Fragment,PostScriptResourceScan Scan) ScanPostScript(
        int page,IReadOnlyList<string> resourcePath,int languageLevel,CancellationToken cancellationToken)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        CheckExtraction();
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(resourcePath);
        int count=resourcePath.Count;
        if (count is <1 or >64) throw new ArgumentException("Expected a bounded XObject path.",nameof(resourcePath));

        var root=SourcePage(page).Resources;
        var resources=root;
        var seen=new HashSet<Dict>();
        for (int i=0;i<count;i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string name=resourcePath[i];
            if (name==null || name.Length>65536 || name.AsSpan().IndexOfAnyExceptInRange((char)1,(char)255)>=0 ||
                file.Dictionary(resources.Get("XObject")) is not { Stream:null } objects ||
                file.Dictionary(objects.Get(name)) is not { Stream:not null,Number:int number } target ||
                file.Resolve(target.Get("Type")) is not (null or "XObject") || !seen.Add(target))
                throw new ArgumentException("Unresolved or recursive XObject path.",nameof(resourcePath));
            if (i==count-1)
            {
                var program=ReadPostScriptXObject(number,languageLevel,cancellationToken);
                var scan=new PostScriptResourceScan(file,resources,cancellationToken);
                string coverage=scan.Inspect(program.Bytes.Span);
                var report=new PdfPostScriptResourceInspection(page,number,program.ProgramObjectNumber,
                    program.UsesFormSubtype,program.UsesLevel1,coverage,scan.References.AsReadOnly())
                {
                    DerivedReferences=scan.Derived.AsReadOnly(),
                    MatchesListedFontPolicy=scan.MatchesListedFontPolicy,
                    FontAssessment=scan.FontAssessment
                };
                return (report,program,scan);
            }
            if (file.Name(target.Get("Subtype"))!="Form" || file.PostScriptObject(target) ||
                file.Resolve(target.Get("Resources")) is not (null or Dict { Stream:null }))
                throw new ArgumentException("Expected an ordinary form in the XObject path.",nameof(resourcePath));
            // 7.8.3. An absent local dictionary falls back to the page's
            // resources. A supplied dictionary replaces that scope as a whole.
            resources=file.ProgramResources(target,root);
        }
        throw new ArgumentException("Missing PostScript XObject.",nameof(resourcePath));
    }
}

// 8.8.2 and 14.2. Keep direct token matches separate from derived
// candidates. Program text never supplies a path or a
// resource to open. Distinguish PDF resource keys from BaseFont names.
sealed class PostScriptResourceScan
{
    readonly Dictionary<string,Dict?> bases=new(StringComparer.Ordinal);
    readonly Dict? fonts;
    readonly HashSet<string> sets=new(StringComparer.Ordinal);
    readonly PdfFile file;
    readonly CancellationToken cancellation;
    internal readonly List<PdfPostScriptResourceReference> References=[],Derived=[];
    int depth;
    internal bool OnlyEligibleKinds { get; }
    internal PdfPostScriptFontAssessment FontAssessment { get; private set; }=new("Unresolved",null,null,0,0);

    internal PostScriptResourceScan(PdfFile file,Dict resources,CancellationToken token)
    {
        this.file=file;
        cancellation=token;
        var rawFonts=file.Resolve(resources.Get("Font"));
        fonts=rawFonts is Dict { Stream:null } map ? map : null;
        OnlyEligibleKinds=rawFonts is null or Dict { Stream:null };
        if (fonts!=null)
        {
            int budget=4<<20;
            if (fonts.Count>65536) throw new InvalidDataException("PostScript font resource limit.");
            foreach (var raw in fonts.Values)
            {
                token.ThrowIfCancellationRequested();
                if (file.Resolve(raw) is not { } entry) continue;
                if (entry is not Dict { Stream:null } font)
                {
                    OnlyEligibleKinds=false;
                    continue;
                }
                // In particular a Type 3 font need not have a BaseFont.
                // Table 110 groups multiple master instances with Type 1.
                if (file.Name(font.Get("Type"))!="Font" ||
                    file.Name(font.Get("Subtype")) is not ("Type1" or "MMType1" or "TrueType"))
                    OnlyEligibleKinds=false;
                if (file.Resolve(font.Get("BaseFont")) is not string key) continue;
                if ((budget-=1+key.Length)<0) throw new InvalidDataException("PostScript font resource limit.");
                if (!bases.TryAdd(key,font) && bases[key]!=font) bases[key]=null;
            }
        }
        var entries=file.Array(resources.Get("ProcSet"));
        if (entries.Length>65536) throw new InvalidDataException("PostScript procedure set limit.");
        foreach (var raw in entries)
        {
            token.ThrowIfCancellationRequested();
            if (file.Resolve(raw) is string name && StandardSet(name)) sets.Add(name);
        }
    }

    static bool StandardSet(string? name) => name is "PDF" or "Text" or "ImageB" or "ImageC" or "ImageI";

    string Binding(string? key,out int? number,out string? kind)
    {
        number=null;
        kind=null;
        if (key==null) return "IndirectOperand";
        if (key.Length==0 || !bases.TryGetValue(key,out var item))
            return fonts?.Get(key)!=null ? "ResourceKeyOnly" : "NoListedBaseFont";
        if (item==null) return "AmbiguousBaseFont";
        number=item.Number;
        return FontKind(item,out kind);
    }

    // A monitor can identify a precise resource even if several fonts
    // share a BaseFont name. Never infer that binding from a name alone.
    internal string ObservedFont(PdfPostScriptFontUse use)
    {
        if (fonts==null || file.Dictionary(fonts.Get(use.ResourceKey)) is not { Stream:null } font ||
            use.FontObjectNumber!=font.Number) return "Unresolved";
        if (use.BaseFont!=null && use.BaseFont!=file.Name(font.Get("BaseFont"))) return "Unresolved";
        string kind=FontKind(font,out _);
        return kind=="AllowedBaseFont" && use.BaseFont==null ? "Unresolved" : kind;
    }

    string FontKind(Dict item,out string? kind)
    {
        kind=file.Name(item.Get("Subtype")) switch
        {
            "Type1"=>"Type1", "TrueType"=>"TrueType", "Type0"=>"Type0",
            "Type3"=>"Type3", "MMType1"=>"MMType1", _=>"Unknown"
        };
        if (file.Name(item.Get("Type"))!="Font" || kind=="Unknown") return "ReviewFontKind";
        return kind is "Type1" or "TrueType" or "MMType1" ? "AllowedBaseFont" : "OtherListedFont";
    }

    void Font(int at,string op,string? key,bool derived=false)
    {
        string match=Binding(key,out var number,out var kind);
        (derived ? Derived : References).Add(new(at,op,"Font",match,depth,number,kind));
    }

    void Procedure(int at,string op,string? key,bool derived=false)
    {
        string match=key==null ? "IndirectOperand" : StandardSet(key) ? "PdfProcedureSetName" : "OtherProcedureSet";
        (derived ? Derived : References).Add(new(at,op,"ProcSet",match,depth,DeclaredProcedureSet:key==null ? null : sets.Contains(key)));
    }

    internal bool MatchesListedFontPolicy => FontAssessment.Status=="Checked";

    internal string Inspect(ReadOnlySpan<byte> data)
    {
        References.Clear();
        Derived.Clear();
        depth=0;
        var policy=new PostScriptListedFonts(key=>Binding(key,out _,out _),cancellation);
        string coverage=Scan(data,policy);
        FontAssessment=coverage=="TextScanned" ? policy.Check() : new("Unresolved",coverage,null,0,0);
        if (OnlyEligibleKinds && !MatchesListedFontPolicy)
            FontAssessment=FontAssessment with { Status="NoOtherFontKinds" };
        return coverage;
    }

    string Scan(ReadOnlySpan<byte> data,PostScriptListedFonts policy)
    {
        const int maxBytes=4<<20;
        var scanner=new PostScriptTokens(data[..Math.Min(maxBytes,data.Length)],cancellation);
        var operands=new PostScriptOperands();
        PostScriptToken previous=default,before=default;
        int tokens=0;
        while (scanner.Next(out var token))
        {
            if (++tokens>250_000 || References.Count>=2048 || Derived.Count>=2048) return "InspectionLimit";
            policy.Note(token);
            int at=token.Offset;
            switch (token.Operator)
            {
                case "{":
                    if (++depth>256) return "InspectionLimit";
                    break;
                case "}":
                    if (--depth<0) return "UnbalancedProcedure";
                    break;
                case "findfont":
                    Font(at,"findfont",previous.Literal);
                    break;
                case "selectfont":
                    Font(at,"selectfont",previous.Numeric ? before.Literal : null);
                    break;
                case "findresource" or "resourcestatus":
                    if (previous.Literal=="Font") Font(at,token.Operator,before.Literal);
                    else if (previous.Literal=="ProcSet") Procedure(at,token.Operator,before.Literal);
                    else if (previous.Literal==null)
                        References.Add(new(at,token.Operator,"Resource","IndirectCategory",depth));
                    break;
                case "load" or "where" when StandardSet(previous.Literal):
                    Procedure(at,token.Operator,previous.Literal);
                    break;
                case "currentfile" or "eexec" or "readstring" or "readhexstring" or "setobjectformat":
                    return "OpaqueInput";
            }
            var (category,key)=operands.Trace(token);
            if (operands.Exhausted) return "InspectionLimit";
            if (key!=null && token.Operator is { } op)
            {
                bool direct=op switch
                {
                    "selectfont"=>previous.Numeric && before.Literal!=null,
                    "findresource" or "resourcestatus"=>previous.Literal!=null && before.Literal!=null,
                    _=>previous.Literal!=null
                };
                if (!direct)
                {
                    if (category=="Font") Font(at,op,key,true);
                    else if (category=="ProcSet" && (op is not ("load" or "where") || StandardSet(key)))
                        Procedure(at,op,key,true);
                }
            }
            before=previous;
            previous=token;
        }
        if (data.Length>maxBytes) return "InspectionLimit";
        return scanner.Stopped ?? (depth==0 ? "TextScanned" : "UnbalancedProcedure");
    }
}
