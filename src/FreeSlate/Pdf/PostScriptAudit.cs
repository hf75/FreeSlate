namespace FreeSlate.Pdf;

// 8.8.2. Scan stored definitions in their resource scope. The same XObject
// map can be shared by pages with different font maps. Do not equate static
// evidence with an executed operator or feed a program to the print path.
sealed class PostScriptAudit(PdfFile file,PdfDiagnostics report,CancellationToken cancel)
{
    readonly Dictionary<Dict,HashSet<Dict>> groups=[];
    readonly HashSet<Dict> inspected=[];
    int bytes=8<<20, programs=64, scopes=64;

    internal void Note(Dict group,Dict program)
    {
        if (file.Version=="2.0" || program.Stream==null || !file.PostScriptObject(program)) return;
        if (!groups.TryGetValue(group,out var items)) groups[group]=items=[];
        items.Add(program);
    }

    internal void Inspect(Dict resources)
    {
        if (groups.Count==0 || file.Dictionary(resources.Get("XObject")) is not { } group ||
            !groups.TryGetValue(group,out var items) || !inspected.Add(resources)) return;
        if (--scopes<0)
        {
            if (scopes==-1)
                file.ContentViolation("8.8.2","postscript.scopeLimit",
                    "Some PostScript font inventories could not be checked within the resource scope budget.",
                    resources.Number,"Limitation");
            return;
        }
        var scan=new PostScriptResourceScan(file,resources,cancel);
        foreach (var item in items)
        {
            cancel.ThrowIfCancellationRequested();
            if (!InspectProgram(item,scan)) return;
            if (file.Dictionary(item.Get("Level1")) is { Stream:not null } level && item!=level)
                if (!InspectProgram(level,scan)) return;
        }
    }

    // False ends this resource scope. A later scope can list different font
    // kinds for the same program, even after the byte budget has run out.
    bool InspectProgram(Dict program,PostScriptResourceScan scan)
    {
        void Advice(string code,string message) => report.Advise(code,message,program.Number,"8.8.2");
        void Unresolved()
        {
            if (!scan.OnlyEligibleKinds)
                file.ContentViolation("8.8.2","postscript.fontUseUnresolved",
                    "Other font types may be listed and the fragment's font use could not be established.",
                    program.Number,"Limitation");
        }
        bool Limit()
        {
            Advice("PostScriptScanLimit","The static inspection budget was exhausted before all programs were checked.");
            Unresolved();
            return false;
        }
        if (!file.AccessRights.CanCopy)
        {
            Advice("PostScriptScanRights","Static inspection was omitted because copying is restricted.");
            Unresolved();
            return false;
        }
        if (--programs<0 || program.Stream!.Length>bytes) return Limit();
        try
        {
            if (!file.DataAvailable(program))
            {
                Advice("PostScriptUnresolved","The external program was unavailable.");
                Unresolved();
                return true;
            }
            byte[] data=file.Decode(program);
            if ((bytes-=data.Length)<0) return Limit();
            string coverage=scan.Inspect(data);
            if (coverage!="TextScanned")
                Advice("PostScriptUnresolved","Some program data could not be inspected as text.");
            // Only a proved unconditional lookup can be a file finding.
            // The token scan below includes dead branches and stays advisory.
            if (scan.FontAssessment.Status=="OtherListedFont")
                file.ContentViolation("8.8.2","postscript.fontKind",
                    "An unconditional findfont targets a listed font outside the Type 1 and TrueType families.",
                    program.Number);
            else if (scan.FontAssessment.Status=="Unresolved") Unresolved();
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
            Unresolved();
        }
        return true;
    }
}
