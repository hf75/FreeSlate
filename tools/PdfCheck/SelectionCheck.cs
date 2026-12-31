using System.Text.Json;
using FreeSlate;

// What a pointer selects on a page. Each question is an array: its name and numbers in points or offsets.
internal static class SelectionCheck
{
    static double[] Corners(PdfQuad q) => [..new[] { q.TopLeft,q.TopRight,q.BottomLeft,q.BottomRight }
        .SelectMany(p => new[] { Math.Round(p.X,3),Math.Round(p.Y,3) })];

    internal static int Run(PdfDocument pdf,int page,string request)
    {
        PdfPageText text;
        // It outlives the document.
        using (pdf) text = pdf.PageText(page);
        var results = new List<object?>();
        foreach (var question in JsonSerializer.Deserialize<JsonElement[][]>(request)!)
        {
            double D(int i) => question[i].GetDouble();
            PdfPoint At(int i) => new(D(i),D(i+1));
            string Shown(PdfTextRange range) => text[range];
            results.Add(question[0].GetString() switch
            {
                "text" => text.Text,
                "is" => text.IsText(At(1)),
                "offset" => text.OffsetAt(At(1)),
                "between" => Shown(text.Between(At(1),At(3))),
                "word" => Shown(question.Length == 3 ? text.WordAt(At(1)) : text.WordAt((int)D(1))),
                "line" => Shown(question.Length == 3 ? text.LineAt(At(1)) : text.LineAt((int)D(1))),
                "areas" => text.Areas(new((int)D(1),(int)D(2))).Select(Corners).ToArray(),
                "drawn" => text.Areas(text.Between(At(1),At(3))).Select(Corners).ToArray(),
                "cursor" => text.CursorAt((int)D(1)) is { } cursor ? Corners(cursor) : null,
                _ => throw new InvalidDataException("Unknown question.")
            });
        }
        Console.WriteLine(JsonSerializer.Serialize(results));
        return 0;
    }
}
