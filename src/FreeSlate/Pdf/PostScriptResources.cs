using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A possible resource reference at a zero-based byte offset in the
/// selected decoded program. ProcedureDepth counts enclosing brace pairs.
/// Neither a lexical match nor a missing match proves a runtime lookup.</summary>
public sealed record PdfPostScriptResourceReference(int Offset, string Operator, string Category,
    string Match, int ProcedureDepth, int? FontObjectNumber = null, string? FontSubtype = null,
    bool? DeclaredProcedureSet = null);

/// <summary>Lexical findings for a single explicit resource path. No code,
/// font names, external resource keys or procedure definitions are returned.</summary>
public sealed record PdfPostScriptResourceInspection(int Page, int ObjectNumber, int ProgramObjectNumber,
    bool UsesFormSubtype, bool UsesLevel1, string Coverage, IReadOnlyList<PdfPostScriptResourceReference> References)
{
    /// <summary>Separate candidates from literal stack operations and simple
    /// definitions. Offsets can coincide with unresolved lexical reports.</summary>
    public IReadOnlyList<PdfPostScriptResourceReference> DerivedReferences { get; init; }=[];

    /// <summary>The selected bytes use only the restricted straight-line
    /// grammar and each findfont has a unique listed Type 1 or TrueType
    /// BaseFont. This neither validates the fonts nor authorizes execution.</summary>
    public bool MatchesListedFontPolicy { get; init; }

    public string Scope => "Static token matches only. No PostScript execution or runtime conformance assessment.";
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

    (PdfPostScriptResourceInspection Report,PdfPostScriptFragment Fragment) ScanPostScript(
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
                    MatchesListedFontPolicy=scan.MatchesListedFontPolicy
                };
                return (report,program);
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

    internal PostScriptResourceScan(PdfFile file,Dict resources,CancellationToken token)
    {
        this.file=file;
        cancellation=token;
        fonts=file.Dictionary(resources.Get("Font"));
        if (fonts!=null)
        {
            int budget=4<<20;
            foreach (var raw in fonts.Values)
            {
                token.ThrowIfCancellationRequested();
                if (file.Dictionary(raw) is not { Stream:null } font ||
                    file.Resolve(font.Get("BaseFont")) is not string key) continue;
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

    void Font(int at,string op,string? key,bool derived=false)
    {
        string match;
        int? number=null;
        string? kind=null;
        if (key==null) match="IndirectOperand";
        else if (!bases.TryGetValue(key,out var item))
            match=fonts?.Get(key)!=null ? "ResourceKeyOnly" : "NoListedBaseFont";
        else if (item==null) match="AmbiguousBaseFont";
        else
        {
            number=item.Number;
            kind=file.Name(item.Get("Subtype")) switch
            {
                "Type1"=>"Type1", "TrueType"=>"TrueType", "Type0"=>"Type0",
                "Type3"=>"Type3", "MMType1"=>"MMType1", _=>"Unknown"
            };
            match=kind switch
            {
                "Type1" or "TrueType"=>"AllowedBaseFont",
                "Unknown" or "MMType1"=>"ReviewFontKind",
                _=>"OtherListedFont"
            };
        }
        (derived ? Derived : References).Add(new(at,op,"Font",match,depth,number,kind));
    }

    void Procedure(int at,string op,string? key,bool derived=false)
    {
        string match=key==null ? "IndirectOperand" : StandardSet(key) ? "PdfProcedureSetName" : "OtherProcedureSet";
        (derived ? Derived : References).Add(new(at,op,"ProcSet",match,depth,DeclaredProcedureSet:key==null ? null : sets.Contains(key)));
    }

    internal bool MatchesListedFontPolicy { get; private set; }

    bool Listed(string name) =>
        name.Length>0 && bases.TryGetValue(name,out var font) && font!=null &&
        file.Name(font.Get("Type"))=="Font" && file.Name(font.Get("Subtype")) is "Type1" or "TrueType";

    internal string Inspect(ReadOnlySpan<byte> data)
    {
        const int maxBytes=4<<20;
        var scanner=new PostScriptTokens(data[..Math.Min(maxBytes,data.Length)],cancellation);
        var operands=new PostScriptOperands();
        var policy=new PostScriptListedFonts();
        Func<string,bool> listed=Listed;
        bool accepted=true;
        PostScriptToken previous=default,before=default;
        int tokens=0;
        while (scanner.Next(out var token))
        {
            if (++tokens>250_000 || References.Count>=2048 || Derived.Count>=2048) return "InspectionLimit";
            accepted=accepted && policy.Accept(token,listed);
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
        MatchesListedFontPolicy=accepted && scanner.Stopped==null && depth==0;
        return scanner.Stopped ?? (depth==0 ? "TextScanned" : "UnbalancedProcedure");
    }
}
