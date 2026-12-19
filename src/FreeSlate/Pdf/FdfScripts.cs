using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfFdfDocument
{
    // FDF parse and JSON inspection expose only the phase inventory. Decode
    // individual bodies after a separate approval for that phase and entry.
    internal IEnumerable<(string Phase,string? Name,object Code)> Programs(bool after)
    {
        if (Scripts==null || Source.Dictionary(root.Get("JavaScript")) is not { } programs) yield break;
        if (!after)
        {
            var entries = Source.Array(programs.Get("Doc"));
            for (int i=0; i<entries.Length; i+=2)
                yield return ("FDF.Doc",(string)Source.Resolve(entries[i])!,Source.Resolve(entries[i+1])!);
            if (Source.Resolve(programs.Get("Before")) is { } before) yield return ("FDF.Before",null,before);
        }
        else
        {
            if (Source.Resolve(programs.Get("After")) is { } done) yield return ("FDF.After",null,done);
            if (Source.Resolve(programs.Get("AfterPermsReady")) is { } ready)
                yield return ("FDF.AfterPermsReady",null,ready);
        }
    }

    internal string ProgramText(object value,ref int budget)
    {
        byte[] bytes = value switch
        {
            byte[] data => data,
            Dict { Stream:not null } d when Source.Resolve(d.Get("F"))==null => Source.Decode(d),
            _ => throw new InvalidDataException("A local FDF script is required.")
        };
        if (bytes.Length>1_048_576 || (budget-=bytes.Length+1)<0)
            throw new InvalidDataException("FDF script text limit.");
        return Source.DecodeTextString(bytes,stream:value is Dict);
    }
}

public sealed partial class PdfDocument
{
    /// <summary>Import field values with an explicitly supplied document-level
    /// script host. Keep one isolated host context for this import. The default
    /// import without a host never evaluates scripts. A refusal, cancellation
    /// or exception restores local field edits. External effects by the host
    /// cannot be rolled back. The callback may inspect but cannot mutate fields.</summary>
    public void ImportFdf(PdfFdfDocument data,IPdfActionHost host,CancellationToken cancellationToken=default)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(data);
        ArgumentNullException.ThrowIfNull(host);
        cancellationToken.ThrowIfCancellationRequested();
        if (inActionCallback) throw new InvalidOperationException("Reentrant FDF import.");
        if (!AccessRights.CanFillForms || data.HasScripts && !AccessRights.CanCopy)
            throw new UnauthorizedAccessException("PDF permissions prohibit this form import.");
        RequirePresentation();
        if (data.Pages.Count!=0)
            throw new NotSupportedException("Importing FDF pages requires a separate copy with WriteFdfPages.");
        if (data.Scripts is { DocumentCount: >1024 })
            throw new InvalidDataException("FDF script count limit.");
        int budget = 4_194_304;
        void Dispatch(bool after)
        {
            foreach (var (phase,name,code) in data.Programs(after))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (phase=="FDF.AfterPermsReady") _=SignatureRestrictions;
                if ((budget-=(name?.Length ?? 0)+1)<0)
                    throw new InvalidDataException("FDF script names limit.");
                var notice=new PdfActionNotice("JavaScript",phase,1,null,null);
                inActionCallback=true;
                try
                {
                    if (!host.Allow(notice)) throw new UnauthorizedAccessException("FDF script was not authorised.");
                    cancellationToken.ThrowIfCancellationRequested();
                    string script=data.ProgramText(code,ref budget);
                    if (!host.Handle(new PdfActionRequest(notice){ Name=name, Script=script }))
                        throw new InvalidOperationException("The FDF script host declined the program.");
                }
                finally { inActionCallback=false; }
                cancellationToken.ThrowIfCancellationRequested();
            }
        }

        var prior=CaptureFields();
        try
        {
            Dispatch(false);
            ImportFdfValues(data.Fields,cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            Dispatch(true);
        }
        catch
        {
            RestoreFields(prior);
            throw;
        }
    }
}
