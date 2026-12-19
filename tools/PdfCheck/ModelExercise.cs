using System.Text.Json;
using FreeSlate;
using FreeSlate.Pdf;

static class ModelExercise
{
    public static int Run(string[] args)
    {
        int failed=0;
        bool full=args[0] is "model-data" or "model-prc";
        foreach (var file in args.Skip(1))
        {
            try
            {
                var raw=File.ReadAllBytes(file);
                var model=args[0]=="model-prc"?new PrcReader().Read(raw,true):
                    ArtworkDecoder.Read(Path.GetExtension(file)[1..].ToUpperInvariant(),raw);
                model.Validate();
                if (args[0]=="model-grids")
                {
                    using var output=new BinaryWriter(Console.OpenStandardOutput(),System.Text.Encoding.UTF8,true);
                    foreach (var mesh in model.Parts.SelectMany(p=>p.Meshes))
                    {
                        output.Write(mesh.Stride);
                        output.Write(mesh.Positions.Count);
                        foreach (var vertex in mesh.Positions)
                        {
                            output.Write(vertex.X); output.Write(vertex.Y); output.Write(vertex.Z);
                        }
                    }
                    continue;
                }
                Console.WriteLine(JsonSerializer.Serialize(new { file, model.Warnings, count=model.Parts.Count,
                    triangles=model.Parts.SelectMany(p=>p.Meshes).Where(m=>m.Stride==3).Sum(m=>m.Indices.Count/3),
                    lines=model.Parts.SelectMany(p=>p.Meshes).Where(m=>m.Stride==2).Sum(m=>m.Indices.Count/2),
                    points=model.Parts.SelectMany(p=>p.Meshes).Where(m=>m.Stride==1).Sum(m=>m.Indices.Count),
                    tracks=model.Parts.Count(p=>p.Frames.Count>0), lights=model.Lights.Count,
                    modifiers=model.Parts.SelectMany(p=>p.Meshes).Where(m=>m.Modifier!=null).Select(m=>new
                    {
                        before=m.Indices.Count, after=m.At(1,100).Indices.Count,
                        differs=!m.At(1,100).Positions.SequenceEqual(m.Positions)
                    }),
                    cameras=model.Parts.Count(p=>p.IsCamera), data=full ? model : null }));
            }
            catch (Exception ex)
            {
                failed++;
                Console.WriteLine(JsonSerializer.Serialize(new { file,error=ex.Message,details=ex.ToString() }));
            }
        }
        return failed==0 ? 0 : 1;
    }
}
