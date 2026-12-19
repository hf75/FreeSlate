namespace FreeSlate.Pdf;

// ISO 32000-1 Table 310 and ISO 32000-2 Table 321. Directions denote
// incident rays. A zero direction follows the viewing camera.
sealed class ArtworkLight
{
    readonly PdfPoint3 ambient;
    internal PdfPoint3 AddedAmbient { get; }
    readonly IReadOnlyList<PdfArtworkLight> lights;
    readonly PdfPoint3 direction;
    readonly bool unlit;

    internal ArtworkLight(string scheme,PdfArtworkModel model,PdfMatrix3 camera)
    {
        direction=camera.Z.Normal;
        PdfPoint3 a=new(-2,-1.5,-.5),b=new(2,1.1,-2.5),c=new(0,0,2);
        // A named scheme replaces the model lights. Its ambient colour is
        // added to the shaded material, including zero diffuse components.
        ambient=scheme=="Artwork" ? model.Ambient : default;
        AddedAmbient=scheme switch
        {
            "Hard"=>PdfPoint3.White*.5,"Headlamp"=>PdfPoint3.White*.1,_=>default
        };
        lights=scheme switch
        {
            "White"=>[new(new(.38,.38,.45),a),new(new(.6,.6,.67),b),new(new(.5,.5,.57),new(-.5,0,2))],
            "Day"=>[new(new(.5,.5,.5),a),new(new(.8,.8,.9),b),new(new(.9,.9,.9),new(.02,.01,2))],
            "Night"=>[new(new(1,.75,.39),a),new(new(.31,.47,.55),b),new(new(.5,.5,1),c)],
            "Hard"=>[new(new(.5,.5,.5),new(-1.5,-1.5,-1.5)),new(new(.8,.8,.9),new(1.5,1.5,-1.5)),
                new(new(.9,.9,.9),new(-.5,0,2))],
            "Primary"=>[new(new(1,.2,.5),a),new(new(.2,1,.5),b),new(new(0,0,1),c)],
            "Blue"=>[new(new(.4,.4,.7),a),new(new(.75,.75,.95),b),new(new(.7,.7,.95),c)],
            "Red"=>[new(new(.8,.3,.4),a),new(new(.95,.5,.7),b),new(new(.95,.4,.5),c)],
            "Cube"=>new PdfPoint3[]{new(1,.01,.01),new(.01,1,.01),new(.01,.01,1),
                new(-1,.01,.01),new(.01,-1,.01),new(.01,.01,-1)}
                .Select(p=>new PdfArtworkLight(PdfPoint3.White*.4,p)).ToArray(),
            "CAD"=>[new(new(.72,.72,.81),default),new(new(.2,.2,.2),a),
                new(new(.32,.32,.32),b),new(new(.36,.36,.36),new(.04,.01,2))],
            "Headlamp"=>[new(new(.8,.8,.9),default)],
            "None"=>[], _=>model.Lights
        };
        unlit=lights.Count==0 && ambient==default;
    }

    internal PdfPoint3 Scale(PdfPoint3 world,PdfPoint3 n)
    {
        if (unlit) return PdfPoint3.White;
        PdfPoint3 result=ambient;
        foreach (var light in lights)
        {
            var ray=light.Direction==default ? direction : light.Direction.Normal;
            double power=1;
            if (light.Position is { } source)
            {
                var delta=world-source;
                double r=delta.Length;
                if (r==0) continue;
                var line=delta*(1/r);
                if (light.SpotAngle is double angle && line.Dot(ray)<Math.Cos(angle*Math.PI/180)) continue;
                var k=light.Attenuation;
                power=1/Math.Max(.000001,k.X+k.Y*r+k.Z*r*r);
                ray=line;
            }
            result+=light.Color*(power*Math.Max(0,-n.Dot(ray)));
        }
        return result;
    }
}
