namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 7.8.3. Only recognized, explicitly named references count here.
    // Implicit default colour spaces and the legacy ProcSet declaration
    // are not selected this way. This is writer advice, never permission
    // to remove definitions or to merge different resource dictionaries.
    sealed class PageResourceUse
    {
        internal readonly record struct Slot(string Category, string Name);
        readonly Dictionary<Dict,HashSet<Slot>> first = [];
        readonly Dictionary<Dict,int> declared = [];
        HashSet<Slot> used = [];
        internal Dict? Active;
        int remaining = 1_000_000;

        internal void Begin(Dict resources)
        {
            if (remaining <= 0) return;
            Active = resources;
            used.Clear();
        }

        internal void Note(Dict resources, string category, string key)
        {
            if (resources != Active || remaining <= 0 || !Explicit(category,key)) return;
            if (used.Add(new(category,key))) remaining--;
        }

        static bool Explicit(string category,string key) =>
            category != "ColorSpace" || key is not ("DefaultGray" or "DefaultRGB" or "DefaultCMYK");

        internal void End(PdfFile file, PdfPage page, bool complete)
        {
            var resources = Active;
            Active = null;
            if (!complete || remaining <= 0 || resources == null) return;
            var report = file.diagnostics!;
            if (!declared.TryGetValue(resources,out int count))
            {
                foreach (var category in new[]{"ExtGState","ColorSpace","Pattern","Shading","XObject","Font","Properties"})
                {
                    if (file.Dictionary(resources.Get(category)) is not { Stream:null } group) continue;
                    foreach (var (key,raw) in group)
                    {
                        report.Cancellation.ThrowIfCancellationRequested();
                        if (--remaining <= 0) return;
                        if (Explicit(category,key) && file.Resolve(raw) != null) count++;
                    }
                }
                declared[resources] = count;
            }
            int? number = page.Page.Number;
            if (used.Count < count)
                report.Advise("UnusedPageResource",
                    "Some page resources were not referenced by the recognized programs on this page.",
                    number,"7.8.3");
            if (first.TryGetValue(resources,out var prior))
            {
                if (!prior.SetEquals(used))
                    report.Advise("SharedPageResourceSet",
                        "Prefer separate resource dictionaries when pages refer to different sets of names.",
                        number,"7.8.3");
            }
            else if (count != 0 && --remaining > 0)
            {
                first.Add(resources,used);
                used = [];
            }
        }
    }

    PageResourceUse? resourceUse;
    internal void BeginPageResources(PdfPage page)
    {
        if (Version == "2.0") (resourceUse ??= new()).Begin(page.Resources);
    }

    internal void NotePageResource(Dict resources,string category,string key) =>
        resourceUse?.Note(resources,category,key);

    internal void EndPageResources(PdfPage page,bool complete) =>
        resourceUse?.End(this,page,complete);
}
