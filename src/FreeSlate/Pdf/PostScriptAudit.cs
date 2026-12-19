namespace FreeSlate.Pdf;

// 8.8.2. Scan stored definitions in their resource scope. The same XObject
// map can be shared by pages with different font maps. Do not equate static
// evidence with an executed operator or feed a program to the print path.
sealed class PostScriptAudit(PdfFile file,PdfDiagnostics report,CancellationToken cancel)
{
    readonly Dictionary<Dict,HashSet<Dict>> groups=[];
    readonly HashSet<Dict> inspected=[];
    int bytes=8<<20, programs=64;
    bool stopped;

    internal void Note(Dict group,Dict program)
    {
        if (file.Version=="2.0" || program.Stream==null || !file.PostScriptObject(program)) return;
        if (!groups.TryGetValue(group,out var items)) groups[group]=items=[];
        items.Add(program);
    }

    internal void Inspect(Dict resources)
    {
        if (stopped || groups.Count==0 || file.Dictionary(resources.Get("XObject")) is not { } group ||
            !groups.TryGetValue(group,out var items) || !inspected.Add(resources)) return;
        foreach (var item in items)
        {
            cancel.ThrowIfCancellationRequested();
            InspectProgram(item,resources);
            if (stopped) return;
            if (file.Dictionary(item.Get("Level1")) is { Stream:not null } level && item!=level)
                InspectProgram(level,resources);
            if (stopped) return;
        }
    }

    void InspectProgram(Dict program,Dict resources)
    {
        void Advice(string code,string message) => report.Advise(code,message,program.Number,"8.8.2");
        void Limit()
        {
            stopped=true;
            Advice("PostScriptScanLimit","The static inspection budget was exhausted before all resource scopes were checked.");
        }
        if (!file.AccessRights.CanCopy)
        {
            stopped=true;
            Advice("PostScriptScanRights","Static inspection was omitted because copying is restricted.");
            return;
        }
        if (--programs<0 || program.Stream!.Length>bytes) { Limit(); return; }
        if (program.Get("F")!=null)
        {
            Advice("PostScriptUnresolved","The external program was not inspected.");
            return;
        }
        try
        {
            byte[] data=file.Decode(program);
            if ((bytes-=data.Length)<0) { Limit(); return; }
            var scan=new PostScriptResourceScan(file,resources,cancel);
            string coverage=scan.Inspect(data);
            if (coverage!="TextScanned")
                Advice("PostScriptUnresolved","Some program data could not be inspected as text.");
            // A successful local derivation refines the lexical placeholder at
            // that byte. Do not turn the same lookup into a second finding.
            var derived=scan.Derived.Select(x=>x.Offset).ToHashSet();
            foreach (var reference in scan.References.Where(x=>!derived.Contains(x.Offset)).Concat(scan.Derived))
            {
                if (reference.Match=="OtherListedFont")
                    Advice("PostScriptFontKind","A possible lookup matches a listed font other than Type 1 or TrueType.");
                else if (reference.Match=="PdfProcedureSetName")
                    Advice("PostScriptProcedureSet","A possible lookup references a PDF procedure set name.");
                else if (reference.Match is not ("AllowedBaseFont" or "OtherProcedureSet"))
                    Advice("PostScriptUnresolved","A candidate lookup cannot be resolved uniquely to an eligible resource.");
            }
        }
        catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
        {
            Advice("PostScriptUnresolved","The program could not be checked against the local resources.");
        }
    }
}
