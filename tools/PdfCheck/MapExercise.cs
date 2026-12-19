using FreeSlate;
using System.Text.Json;

static class MapExercise
{
    // A deterministic private projection tests the boundary between the
    // document reader and a host. It is not a geodetic transformation.
    internal static void Verify(PdfDocument doc,int page,double x,double y)
    {
        int calls=0;
        PdfPoint3? Project(PdfCoordinateReference source,PdfCoordinateReference target,PdfPoint3 input)
        {
            calls++;
            if (source.Epsg!=4326 || !target.Projected || target.Wkt==null) return null;
            return new(input.Y*12,input.X*5,input.Z);
        }
        var result=doc.MapPosition(page,x,y,Project);
        Console.WriteLine(JsonSerializer.Serialize(new { calls,result }));
    }
}
