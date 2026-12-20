namespace FreeSlate;

/// <summary>Separate public name roles in the active unencrypted PDF 2.0 wrapper.</summary>
public enum PdfPayloadNameField { EmbeddedFiles, F, UF }

/// <summary>Disjoint evidence counts for one role. Each supplied spelling is
/// classified once. Similar spellings with producer evidence are also
/// reported separately so the reviewer can compare the evidence.</summary>
public sealed record PdfPayloadNameCounts(int ContainsOriginal, int Derived, int SuspectedCopies,
    int WriterConfirmed, int DeclaredIndependent, int WithoutSourceName, int Unknown)
{
    public int Inspected => ContainsOriginal + Derived + SuspectedCopies + WriterConfirmed +
        DeclaredIndependent + WithoutSourceName + Unknown;
    /// <summary>Subset of confirmed or declared names that also triggered a
    /// spelling heuristic. Literal containment always remains a violation.</summary>
    public int SimilarWithEvidence { get; init; }
    internal bool Violation => ContainsOriginal + Derived > 0;
    internal bool Unresolved => SuspectedCopies + Unknown > 0;
}

/// <summary>Table 32 tree keys and the selected payload's file specification
/// names under 7.11.3. No public or private names are included. Results apply
/// only to the supplied source declaration and provenance, and only to naming.</summary>
public sealed record PdfPayloadNameAudit(PdfPayloadNameCounts EmbeddedFiles, PdfPayloadNameCounts F,
    PdfPayloadNameCounts UF)
{
    public bool Completed => EmbeddedFiles.Inspected>0 && !EmbeddedFiles.Unresolved && !F.Unresolved && !UF.Unresolved;
    public string Outcome => EmbeddedFiles.Violation || F.Violation || UF.Violation ? "ViolationsFound" :
        !Completed ? "Incomplete" : EmbeddedFiles.WriterConfirmed>0 ? "WriterConfirmed" :
        EmbeddedFiles.WithoutSourceName>0 ? "DeclaredNameless" : "DeclaredIndependent";
}

public sealed partial class PdfDocument
{
    /// <summary>Inspect all active EmbeddedFiles keys, including companions,
    /// and the selected encrypted payload's F and UF entries. No embedded file
    /// is opened. Use a newly issued or verified receipt, or supply archive
    /// evidence bound to each role and exact byte value in this wrapper.
    /// A named source alone can reveal containment but cannot prove origin.
    /// Missing source information is different from an explicit declaration
    /// that there was never a source name. Supply neither to inventory unknowns.</summary>
    public PdfPayloadNameAudit AuditEncryptedPayloadNames(PdfPayloadSourceName? source=null,
        PdfPayloadNameReceipt? receipt=null,
        PdfPayloadNameEvidence? evidence=null,
        CancellationToken cancellationToken=default)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        cancellationToken.ThrowIfCancellationRequested();
        if (evidence!=null && (source!=null || receipt!=null))
            throw new ArgumentException("Archive evidence already identifies the source.",nameof(evidence));
        if (receipt!=null && !MatchesPayloadNameReceipt(receipt))
            throw new ArgumentException("The receipt belongs to a different wrapper.",nameof(receipt));
        var (keys,selected)=PayloadDirectory(cancellationToken,checkAssociation:true);
        var records=evidence?.ForWrapper(file.Original.Span);
        source??=evidence?.Source;
        byte[]? Name(string field) => file.Resolve(selected.Get(field)) switch
        {
            null => null,
            byte[] { Length:<=65536 } value => value,
            _ => throw new InvalidDataException("Invalid encrypted payload file name.")
        };
        var f=Name("F");
        var uf=Name("UF");
        // A signed assertion cannot substitute for the issuer's actual output
        // shape. Conversely, the shape alone never counts as provenance.
        if (receipt!=null && (keys.Count!=1 || keys[0].Length!=32 ||
            !keys[0].AsSpan().SequenceEqual(f) || !keys[0].AsSpan().SequenceEqual(uf) ||
            keys[0].Any(b=>b is not (>=48 and <=57 or >=97 and <=122))))
            throw new InvalidDataException("Unexpected wrapper naming layout for an issued receipt.");

        var names=source?.Original!=null ? new PayloadNames(Stream.Null,source) : null;
        PdfPayloadNameCounts Count(PdfPayloadNameField field,IEnumerable<byte[]> values)
        {
            int contained=0, derived=0, suspected=0, issued=0, declared=0, nameless=0, unknown=0, similar=0;
            foreach (var bytes in values)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var origin=PdfPayloadKeyOrigin.Unknown;
                if (records is { Count:>0 }) records.Remove((field,Convert.ToHexString(bytes)),out origin);
                string text=names==null ? "" : file.Text(bytes);
                if (origin==PdfPayloadKeyOrigin.Derived) derived++;
                else if (names!=null && names.ContainsOriginal(bytes,text)) contained++;
                else
                {
                    bool match=names!=null && names.LooksDerived(bytes,text);
                    if (receipt!=null) issued++;
                    else if (source is { Original:null }) nameless++;
                    else if (origin==PdfPayloadKeyOrigin.Independent) declared++;
                    else if (match) suspected++;
                    else unknown++;
                    if (match && (receipt!=null || origin==PdfPayloadKeyOrigin.Independent)) similar++;
                }
            }
            return new(contained,derived,suspected,issued,declared,nameless,unknown) { SimilarWithEvidence=similar };
        }
        var audit=new PdfPayloadNameAudit(Count(PdfPayloadNameField.EmbeddedFiles,keys),
            Count(PdfPayloadNameField.F,f==null ? [] : [f]), Count(PdfPayloadNameField.UF,uf==null ? [] : [uf]));
        if (records is { Count:>0 }) throw new InvalidDataException("Unmatched payload name evidence.");
        cancellationToken.ThrowIfCancellationRequested();
        return audit;
    }
}
