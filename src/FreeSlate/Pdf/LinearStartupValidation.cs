namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // F.3.5 specifies a closed set. In particular, finding a path from
    // the catalog to an object does not make it an opening dependency.
    void CheckLinearStartup(Func<int,bool> inside)
    {
        int work=8_000_000;
        var allowed=new HashSet<int>();
        if (Catalog.Number is int root) allowed.Add(root);
        void Step()
        {
            if (--work<0) throw new NotSupportedException("Linearized startup inspection limit.");
            if ((work & 4095)==0) diagnostics!.Cancellation.ThrowIfCancellationRequested();
        }
        void Include(object? value)
        {
            while (value is Reference r)
            {
                Step();
                if (!index.TryGetValue(r.Id,out var address) || address.Offset<0 ||
                    address.Generation!=r.Generation || !allowed.Add(r.Id)) return;
                if (!inside(LinearOffset(r.Id)))
                    LinearIssue("F.3.5","LinearStartupObject",
                        "Keep objects required at document opening with the catalog.",r.Id);

                // A compressed member brings its physical container. The
                // other members still need independent justifications.
                if (address.Container!=0 && allowed.Add(address.Container) &&
                    cache.GetValueOrDefault(address.Container) is Dict stream &&
                    stream.Get("Length") is Reference length &&
                    index.TryGetValue(length.Id,out var size) && size.Generation==length.Generation &&
                    size.Container==0) allowed.Add(length.Id);
                if (!cache.TryGetValue(r.Id,out var resolved)) return;
                value=StoredValue(r.Id,resolved);
            }
        }

        foreach (string key in new[]{"ViewerPreferences","PageMode","Threads","OpenAction","AcroForm"})
            Include(Catalog.Get(key));
        foreach (var thread in Array(Catalog.Get("Threads")))
        {
            Step();
            Include(thread);
        }
        Include(trailer.Get("Encrypt"));
        if (Dictionary(trailer.Get("Encrypt")) is { } security)
            foreach (var entry in StoredReferences(security)) Include(entry);
        foreach (int id in index.Keys)
        {
            Step();
            if (id!=0 && !allowed.Contains(id) && inside(LinearOffset(id)))
                LinearIssue("F.3.5","LinearStartupExtra",
                    "Move this object out of the document opening section. Only the form root belongs here, along with the other specified startup objects.",id);
        }
    }
}
