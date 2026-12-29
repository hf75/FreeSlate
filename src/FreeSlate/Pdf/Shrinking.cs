using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Store the pictures and the fonts of the document in less room.</summary>
    /// <returns>How many bytes less they take.</returns>
    internal long BuildShrunk(ObjectPlan plan,PdfShrinkOptions options,CancellationToken token)
    {
        RequireContentChange();
        var objects = new PdfFile.PlannedObjects(file,plan);
        var sizes = new Dictionary<Dict,(double Across,double Down,PdfPage Page,Dict Resources)>(ReferenceEqualityComparer.Instance);
        var drawn = new DrawnObjects(file,pages,p => Reader(p,token),token);
        // At what size annotations and the cells of patterns show something is not looked into.
        var kept = drawn.Aside();
        var letters = options.Fonts ? new FontShrinking(this,objects,drawn,token) : null;
        for (int number = 1; number <= pages.Count; number++)
        {
            token.ThrowIfCancellationRequested();
            using var part = file.Part();
            var page = Page(number);
            var trace = new ContentTrace(token);
            var reader = Reader(page,token,trace);
            reader.TracePage();
            foreach (var run in trace.Runs)
                foreach (var mark in run.Marks.OfType<ContentTrace.ImageMark>())
                {
                    if (mark.Image.Number == null) continue;
                    double across = Math.Sqrt(mark.Ctm.A*mark.Ctm.A+mark.Ctm.B*mark.Ctm.B)/72, down = Math.Sqrt(mark.Ctm.C*mark.Ctm.C+mark.Ctm.D*mark.Ctm.D)/72;
                    if (!sizes.TryGetValue(mark.Image,out var known)) known = (0,0,page,run.Resources);
                    sizes[mark.Image] = known with { Across = Math.Max(known.Across,across),Down = Math.Max(known.Down,down) };
                }
            letters?.Take(trace,page);
            foreach (var cell in trace.Repeated)
                kept.UnionWith(drawn.Reach([(cell,() => file.Decode(cell),file.ProgramResources(cell,page.Resources))],reader));
        }
        long saved = 0;
        var masks = new Dictionary<Dict,(Reference?,long)>(ReferenceEqualityComparer.Instance);
        bool changed = false;
        foreach (var (image,(across,down,page,resources)) in sizes)
        {
            token.ThrowIfCancellationRequested();
            if (kept.Contains(image)) continue;
            using var part = file.Part();
            if (Reader(page,token).Smaller(objects,image,resources,(across,down),options,masks,out long less) is not { } smaller) continue;
            objects.Become(file.ReferenceTo(image),smaller);
            saved += less;
            changed = true;
        }
        if (changed) RequireVersion(objects,"1.4");
        return saved+(letters?.Run() ?? 0);
    }
}
