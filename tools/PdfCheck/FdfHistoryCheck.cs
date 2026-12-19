using FreeSlate;
using System.Text.Json;

internal static class FdfHistoryCheck
{
    internal static int Run(PdfDocument basis,string[] args,string? password)
    {
        try
        {
            var options=new PdfSubmissionOptions
            {
                Flags=PdfSubmissionFlags.IncludeAppendSaves|PdfSubmissionFlags.EmbedForm,
                FileName="origin.pdf"
            };
            static PdfFdfDocument Packet(PdfSubmission body)
            {
                using var input=new MemoryStream(body.Data.ToArray());
                return PdfFdfDocument.Open(input);
            }
            if (args is ["fdf-series",_,var field,var first,var second])
            {
                using var session=basis.BeginFdfSubmissions();
                session.Current.SetFieldValues(field,[first]);
                var firstPacket=Packet(session.Prepare(options,password));
                var firstSaved=firstPacket.ReadEmbeddedForm();
                using var firstDoc=basis.OpenFdfDifferences(firstPacket,password);
                var repeated=Packet(session.Prepare(options,password));
                var refreshed=session.Current;
                refreshed.SetFieldValues(field,[second]);
                var lastPacket=Packet(session.Prepare(options,password));
                using var lastDoc=basis.OpenFdfDifferences(lastPacket,password);
                var stripped=Packet(session.Prepare(new PdfSubmissionOptions(),password));
                Console.WriteLine(JsonSerializer.Serialize(new
                {
                    First=firstPacket.ReadDifferences(), Last=lastPacket.ReadDifferences(),
                    FirstSaved=firstSaved, LastSaved=lastPacket.ReadEmbeddedForm(),
                    Repeated=repeated.ReadDifferences().AsSpan().SequenceEqual(firstPacket.ReadDifferences()),
                    Stripped=stripped.HasDifferences||stripped.HasEmbeddedForm,
                    PrefixCount=basis.Revisions.Count, FirstCount=firstDoc.Revisions.Count,
                    LastCount=lastDoc.Revisions.Count, Origin=basis.SourceSha256,
                    Current=session.Current.SourceSha256, Opened=lastDoc.SourceSha256,
                    FirstValue=firstDoc.Fields.Single(f=>f.Name==field).Values.Single(),
                    LastValue=lastDoc.Fields.Single(f=>f.Name==field).Values.Single()
                }));
            }
            else
            {
                using var input=File.OpenRead(args[2]);
                using var series=basis.BeginFdfSubmissions();
                using var advance=args[0]=="fdf-advance" ? PdfDocument.Open(input,password) : null;
                if (advance!=null) series.Advance(advance);
                var data=advance==null ? PdfFdfDocument.Open(input) : Packet(series.Prepare(options,password));
                using var result=basis.OpenFdfDifferences(data,password);
                Console.WriteLine(JsonSerializer.Serialize(new
                {
                    Original=basis.SourceSha256, Opened=result.SourceSha256, Count=result.Revisions.Count,
                    Fields=result.Fields.Select(f=>new {f.Name,f.Values}),
                    Integrity=result.Signatures.Select(i=>i.Integrity),
                    Differences=advance==null ? null : data.ReadDifferences()
                }));
            }
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex.GetType().Name); return 1; }
    }
}
