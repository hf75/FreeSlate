namespace FreeSlate
{
    /// <summary>Content checks by role. Counts describe invocations and scans,
    /// not a count of pages. Suppressed includes hidden and non-painting uses.
    /// Additional includes alternate appearances and icons. Detached is the
    /// grammar check of a program without an actual invocation context.</summary>
    public sealed record PdfContentProgramSummary(string Kind, int Started, int Finished,
        int Suppressed, int Additional, int Detached, int DistinctStreams);
}

namespace FreeSlate.Pdf
{
    sealed class ContentStatistics
    {
        internal sealed class Counts
        {
            internal int Started, Finished, Suppressed, Additional, Detached;
            internal readonly HashSet<int> Streams = [];
        }

        readonly Dictionary<string,Counts> kinds = new(StringComparer.Ordinal);
        // Use the role as well as the stream. An object can be a page
        // Contents entry and a CharProc, with different grammar in each.
        readonly HashSet<(int Stream,string Role)> completed = [];
        readonly HashSet<(Dict Stream,string Role)> appearances = [];
        int? currentPage;
        internal readonly Dictionary<string,int> Operators = new(StringComparer.Ordinal);
        internal PdfDeprecatedFeature? OldFill;
        public void Operator(string name) => Operators[name] = Operators.GetValueOrDefault(name)+1;
        public void DeprecatedFill(int? number,int? page) => OldFill = OldFill == null
            ? new("ContentOperator","F",null,"2.0",number,page,1)
            : OldFill with { Occurrences=OldFill.Occurrences+1 };
        int remaining = 8_000_000;
        long remainingBytes = 1L << 30;

        public Counts Begin(string kind, Dict? owner, int? page, int length, bool suppressed,
            bool additional, bool detached, List<(int Start, int? Number)>? spans = null)
        {
            if (--remaining < 0 || (remainingBytes -= length) < 0)
                throw new InvalidDataException("PDF content validation invocation limit.");
            if (!kinds.TryGetValue(kind,out var counts)) kinds.Add(kind,counts=new());
            counts.Started++;
            if (suppressed) counts.Suppressed++;
            if (additional) counts.Additional++;
            if (detached) counts.Detached++;
            if (owner?.Number is int id) counts.Streams.Add(id);
            if (spans != null)
                foreach (var entry in spans)
                    if (entry.Number is int number) counts.Streams.Add(number);
            if (page != currentPage)
            {
                currentPage=page;
                appearances.Clear();
            }
            return counts;
        }

        public void Finish(Counts counts, Dict? owner, string kind)
        {
            counts.Finished++;
            if (owner == null) return;
            if (owner.Number is int number) completed.Add((number,kind));
            if (kind is "Appearance" or "Icon") appearances.Add((owner,kind));
        }

        public bool SeenAppearance(Dict stream, string kind, int? page) =>
            currentPage==page && appearances.Contains((stream,kind));

        public bool Seen(int number, string role) => completed.Contains((number,role));
        public bool SeenForm(int number) => Seen(number,"Form") || Seen(number,"Appearance") ||
            Seen(number,"Icon") || Seen(number,"SoftMask");

        public PdfContentProgramSummary[] Summary() => kinds.Select(kv =>
            new PdfContentProgramSummary(kv.Key,kv.Value.Started,kv.Value.Finished,kv.Value.Suppressed,
                kv.Value.Additional,kv.Value.Detached,kv.Value.Streams.Count)).ToArray();
    }
}
