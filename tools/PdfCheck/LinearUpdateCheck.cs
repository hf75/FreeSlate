using System.Text.Json;
using FreeSlate;
using FreeSlate.Skia;

internal static class LinearUpdateCheck
{
    internal static int Run(string[] args,string? password)
    {
        int origin=args.Skip(4).FirstOrDefault(s=>s.StartsWith("--offset=")) is { } pos ? int.Parse(pos[9..]) : 0;
        using var file=File.OpenRead(args[1]);
        using var probe=new LinearSessionCommand.Probe(file,origin) { Position=origin };
        var cancelled=new CancellationToken(true);
        try
        {
            using var refused=PdfDocument.TryOpenRevisedLinearized(probe,password,cancelled);
            throw new InvalidOperationException("Accepted pre-cancelled read.");
        }
        catch (OperationCanceledException) { }
        using var doc=PdfDocument.TryOpenRevisedLinearized(probe,password);
        if (probe.Position!=origin) throw new InvalidOperationException("Input moved on open.");
        if (doc==null) return 3;
        int startup=doc.BytesRead;
        try
        {
            probe.Extra++;
            doc.ReadPage(1);
            throw new InvalidOperationException("Accepted changed input.");
        }
        catch (InvalidDataException) { }
        finally { probe.Extra--; }
        try
        {
            doc.ReadPage(1,cancelled);
            throw new InvalidOperationException("Accepted cancelled read.");
        }
        catch (OperationCanceledException) { }
        if (args[2]!="-") Directory.CreateDirectory(args[2]);
        var pages=new List<object>();
        foreach (var number in args[3].Split(',').Select(int.Parse))
        {
            var drawn=doc.ReadPage(number);
            if (probe.Position!=origin) throw new InvalidOperationException("Input moved after read.");
            if (args[2]!="-")
            {
                if (Math.Ceiling(drawn.Scene.Width)*Math.Ceiling(drawn.Scene.Height)>80000000)
                    throw new InvalidDataException("Pixel limit.");
                var png=SkiaScene.Png(drawn.Scene,.75,(int)Math.Ceiling(drawn.Scene.Width),(int)Math.Ceiling(drawn.Scene.Height));
                using var sink=File.Open(Path.Combine(args[2],$"step-{pages.Count}.png"),FileMode.CreateNew,FileAccess.Write);
                sink.Write(png);
            }
            pages.Add(new { number,drawn.Scene.Width,drawn.Scene.Height,doc.BytesRead });
        }
        Console.WriteLine(JsonSerializer.Serialize(new { doc.OriginalHeader,doc.Update,doc.PageCount,doc.BytesRead,
            doc.RangeRequests,doc.Warnings,probe.Reads,startup,pages }));
        return 0;
    }
}
