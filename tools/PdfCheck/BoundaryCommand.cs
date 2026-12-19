using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;
using FreeSlate.Skia;

internal static class BoundaryCommand
{
    sealed record Options(PdfPageBox? Frame=null,PdfPageBox[]? Show=null,
        Dictionary<PdfPageBox,PdfBoxStyle>? Defaults=null,int Dpi=72);

    internal static int Run(PdfDocument doc,string[] args)
    {
        var json=new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive=true,
            Converters={new JsonStringEnumConverter(allowIntegerValues:false)}
        };
        var options=args.Length==5 ? JsonSerializer.Deserialize<Options>(File.ReadAllBytes(args[4]),json) ?? new() : new();
        int number=int.Parse(args[2]);
        var boundaries=doc.PageBoundaries(number,options.Defaults);
        var page=options.Frame is { } box ? doc.ReadPage(number,box) :
            doc.ReadBoundaryPreview(number,options.Show?.ToHashSet(),options.Defaults);
        int dpi=options.Dpi;
        if (dpi is <1 or >2400) throw new ArgumentOutOfRangeException(nameof(options.Dpi));
        int w=checked((int)Math.Ceiling(page.Scene.Width*dpi/72));
        int h=checked((int)Math.Ceiling(page.Scene.Height*dpi/72));
        if (w is <=0 or >65536 || h is <=0 or >65536 || (long)w*h>40000000)
            throw new InvalidDataException("Page preview raster limit.");
        var bytes=SkiaScene.Png(page.Scene,dpi/96d,w,h);
        using var output=new FileStream(args[3],FileMode.CreateNew,FileAccess.Write);
        output.Write(bytes);
        Console.WriteLine(JsonSerializer.Serialize(new{page.Scene.Width,page.Scene.Height,Boundaries=boundaries},json));
        return 0;
    }
}
