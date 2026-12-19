using System.Text.Json;
using FreeSlate;

static class ArtworkMarkupExercise
{
    sealed record Request
    {
        public int Media { get; init; }
        public int View { get; init; }
        public int? Index { get; init; }
        public bool Delete { get; init; }
        public bool Compress { get; init; }
        public bool Current { get; init; }
        public bool Move { get; init; }
        public bool Foreign { get; init; }
        public bool Cancel { get; init; }
        public int? Retarget { get; init; }
        public string? Kind { get; init; }
        public PdfPageRectangle? Rect { get; init; }
        public PdfPoint3? Color { get; init; }
        public double? Stroke { get; init; }
        public string? Author { get; init; }
        public string? Contents { get; init; }
        public PdfArtworkNoteAnchor? Anchor { get; init; }
    }

    static PdfArtworkMarkup Prepare(PdfDocument doc, Request item, PdfArtworkSession? session)
    {
        var model = doc.Artwork(item.Media);
        var view = model.Views[item.View];
        PdfArtworkMarkup edit;
        if (item.Index is int existing)
            edit = doc.ArtworkMarkups(item.Media, view).Single(note => note.AnnotationIndex == existing);
        else if (session != null)
        {
            session.Activate();
            session.SelectView(item.View);
            if (item.Move) session.Navigate(.2);
            edit = PdfArtworkMarkup.AtCurrentView(session, PdfArtworkMarkupKind.Text, default, "", "");
        }
        else edit = new(item.Media, view, PdfArtworkMarkupKind.Text, default, "", "");
        return edit with
        {
            Kind = item.Kind == null ? edit.Kind : Enum.Parse<PdfArtworkMarkupKind>(item.Kind),
            Rectangle = item.Rect ?? edit.Rectangle, Author = item.Author ?? edit.Author,
            Contents = item.Contents ?? edit.Contents, Color = item.Color ?? edit.Color,
            StrokeWidth = item.Stroke ?? edit.StrokeWidth, Delete = item.Delete,
            Anchor = item.Anchor ?? edit.Anchor,
            View = item.Retarget is int index ? model.Views[index] : edit.View
        };
    }

    public static int Run(string[] args, string? password)
    {
        if (args.Length != 4) return 2;
        using var buffer = new MemoryStream();
        try
        {
            var item = JsonSerializer.Deserialize<Request>(args[3]) ?? throw new ArgumentException();
            using var doc = PdfDocument.Open(args[1], password);
            using var foreign = item.Foreign ? PdfDocument.Open(args[1], password) : null;
            using var session = item.Current ? doc.OpenArtwork(item.Media) : null;
            var edit = Prepare(foreign ?? doc, item, session);
            using var cancellation = new CancellationTokenSource();
            if (item.Cancel) cancellation.Cancel();
            var report = doc.WriteArtworkMarkupCopy(buffer, edit, password, compressObjects: item.Compress,
                cancellationToken: cancellation.Token);
            buffer.Position = 0;
            using var reopened = PdfDocument.Open(buffer, password);
            var view = reopened.Artwork(item.Media).Views[item.View];
            var notes = reopened.ArtworkMarkups(item.Media, view).Select(n => new
            {
                kind = n.Kind.ToString(), n.AnnotationIndex, n.ObjectNumber, n.MeasurementObject,
                n.Name, n.Author, n.Contents, n.Color, n.StrokeWidth, n.Anchor, n.Rectangle
            }).ToArray();
            buffer.Position = 0;
            using (var output = new FileStream(args[2], FileMode.CreateNew, FileAccess.Write))
                buffer.CopyTo(output);
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                status = "written", report.Outcome, report.RevisionCount, view = view.ObjectNumber,
                notes, buffer.Length, unchanged = doc.ArtworkMarkups(item.Media,
                    doc.Artwork(item.Media).Views[item.View]).Count
            }));
            return 0;
        }
        catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or
            UnauthorizedAccessException or NotSupportedException or ArgumentException or OperationCanceledException)
        {
            Console.WriteLine(JsonSerializer.Serialize(new { status = ex.GetType().Name, ex.Message, buffer.Length }));
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 2; }
    }
}
