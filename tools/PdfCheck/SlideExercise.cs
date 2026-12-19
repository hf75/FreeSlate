using System.Text.Json;
using FreeSlate;

// Test host. The supplied action is treated as an opaque event and no
// document-provided code is executed.
sealed class SlideExercise(SlideExercise.Settings settings) : IPdfSlideShowHost
{
    internal sealed record Settings
    {
        public string Trigger { get; init; }="A";
        public string? Name { get; init; }
        public string[] Resources { get; init; }=[];
        public string? Picture { get; init; }
        public bool Grant { get; init; }
    }

    int asked,selected,started;
    PdfSlideShowContent? session;
    readonly List<byte[]> reads=[];
    double[]? scene;
    bool marker;

    public bool Allow(PdfActionNotice action)
    {
        asked++;
        return settings.Grant;
    }

    public string? Select(PdfActionRequest script,IReadOnlyList<PdfAlternatePresentation> presentations)
    {
        selected++;
        marker=script.Script=="user_click";
        return settings.Name;
    }

    public bool Start(PdfSlideShowContent content)
    {
        session=content;
        started++;
        reads.Add(content.Root.ToArray());
        foreach (var name in settings.Resources) reads.Add(content.Read(name).ToArray());
        var image=settings.Picture==null ? content.RootScene : content.Scene(settings.Picture);
        if (image!=null) scene=[image.Width,image.Height];
        return true;
    }

    internal int Run(PdfDocument doc,int index)
    {
        var result=doc.DispatchSlideShow(1,index,settings.Trigger,this);
        bool closed=false;
        if (session!=null)
        {
            try { session.Read(session.Presentation.StartResource); }
            catch (ObjectDisposedException) { closed=true; }
        }
        Console.WriteLine(JsonSerializer.Serialize(new
        {
            result.Applied,result.Blocked,asked,selected,started,closed,reads,scene,marker
        }));
        return 0;
    }
}
