namespace FreeSlate.Pdf;

static class ArtworkDecoder
{
    internal static PdfArtworkModel Read(string format,byte[] bytes)
    {
        if (bytes.Length>192*1024*1024) throw new InvalidDataException("3D data size limit.");
        if (bytes.AsSpan().StartsWith("PRC"u8) && format is "PRC" or "" or "application/octet-stream" or "model/prc")
            return new PrcReader().Read(bytes);
        if (bytes.AsSpan().StartsWith("U3D\0"u8) && format is "U3D" or "" or "application/octet-stream")
        {
            // ECMA 4th edition first. Older IFX encoders use different
            // contexts and residuals. Retry at most once in a new reader.
            static bool Malformed(Exception e) => e is InvalidDataException or ArgumentException or
                IndexOutOfRangeException or OverflowException or KeyNotFoundException or EndOfStreamException or NotSupportedException;
            try { return new U3dReader(false).Read(bytes); }
            catch (Exception ex) when (Malformed(ex))
            {
                try { return new U3dReader(true).Read(bytes); }
                catch (Exception second) when (Malformed(second))
                {
                    throw new InvalidDataException("Invalid or unsupported U3D model.",second);
                }
            }
        }
        throw new NotSupportedException("Unsupported 3D stream or format. Keeping the normal appearance.");
    }
}

// ECMA-363 9.4-9.8. Palettes are independent. In particular a node name
// must not shadow a model resource of the same name. External file blocks
// and executable metadata are never resolved.
sealed partial class U3dReader
{
    sealed record Node(string Name,string Resource,int Sides,int Type,(string Name,PdfMatrix3 Matrix)[] Parents);
    sealed record Light(int Type,PdfPoint3 Color,PdfPoint3 Attenuation,double Angle);
    sealed record Material(PdfPoint3 Diffuse,PdfPoint3 Emissive,double Opacity);
    sealed record Shader(string Material,int Flags,Texture[] Textures);

    readonly Dictionary<string,Node> nodes=[];
    readonly Dictionary<string,Light> lights=[];
    readonly Dictionary<string,Material> materials=[];
    readonly Dictionary<string,Shader> shaders=[];
    readonly Dictionary<(string,int),string[]> bindings=[];
    readonly Dictionary<string,Geometry> models=[];
    readonly Dictionary<string,PdfProjection3> cameras=[];
    readonly HashSet<string> warnings=[];
    readonly bool legacy;
    internal U3dReader(bool legacy) => this.legacy=legacy;
    bool plain;
    int blocks;
    long remaining=20_000_000;
    void Charge(long n)
    {
        if (n<0 || (remaining-=n)<0) throw new InvalidDataException("U3D object budget.");
    }

    internal PdfArtworkModel Read(byte[] data)
    {
        Blocks(data,-1,0);
        if (blocks==0) throw new InvalidDataException("Missing U3D file header.");
        var parts=new List<PdfArtworkPart>();
        var paths=new List<PdfMatrix3>();
        var lighting=new List<PdfArtworkLight>();
        PdfPoint3 ambient=default;
        PdfMatrix3? camera=null;
        PdfProjection3? projection=null;
        var children=new Dictionary<string,List<(Node Child,PdfMatrix3 Transform)>>();
        foreach (var node in nodes.Values)
            foreach (var (parent,local) in node.Parents)
            {
                if (!children.TryGetValue(parent,out var entries)) children[parent]=entries=[];
                entries.Add((node,local));
            }
        var active=new HashSet<string>();
        var reached=new HashSet<Node>();
        void Visit(string name,int? parent,int depth)
        {
            if (depth>256 || !active.Add(name)) throw new InvalidDataException("Cyclic U3D graph.");
            if (children.TryGetValue(name,out var entries))
                foreach (var (node,local) in entries)
                {
                    if (parts.Count>=250000) throw new InvalidDataException("U3D instance limit.");
                    reached.Add(node);
                    int id=parts.Count;
                    var world=parent is int i ? local.Then(paths[i]) : local;
                    var meshes=new List<PdfArtworkMesh>();
                    if (node.Type==0x22 && models.TryGetValue(node.Resource,out var model))
                    {
                        var uses=bindings.GetValueOrDefault((node.Name,0)) ?? bindings.GetValueOrDefault((node.Resource,1));
                        Meshes(model,uses,node.Sides,node.Name,meshes);
                    }
                    if (node.Type==0x23 && lights.TryGetValue(node.Resource,out var light))
                    {
                        if (light.Type==0) ambient+=light.Color;
                        else lighting.Add(new(light.Color,world.Z.Normal*-1)
                        {
                            Position=light.Type>=2 ? world.Origin : null, Attenuation=light.Attenuation,
                            SpotAngle=light.Type==3 ? light.Angle : null
                        });
                    }
                    if (node.Type==0x24 && camera==null)
                    {
                        camera=world with { Z=world.Z*-1 };
                        projection=cameras.GetValueOrDefault(node.Name);
                    }
                    parts.Add(new(node.Name,parent,local,meshes.AsReadOnly())
                    {
                        IsCamera=node.Type==0x24,Frames=Frames(node.Name),Visible=node.Sides==0 ? false : null
                    });
                    paths.Add(world);
                    Visit(node.Name,id,depth+1);
                }
            active.Remove(name);
        }
        Visit("",null,0);
        if (reached.Count!=nodes.Count) warnings.Add("Unreachable U3D nodes.");
        if (parts.All(p=>p.Meshes.Count==0)) throw new NotSupportedException("No displayable U3D geometry.");
        return new(parts.AsReadOnly()) { Camera=camera,Projection=projection,Lights=lighting.AsReadOnly(),
            Ambient=ambient,Warnings=Array.AsReadOnly(warnings.Order().ToArray()) };
    }

    void Blocks(ReadOnlyMemory<byte> data,int chain,int depth)
    {
        if (depth>8) throw new InvalidDataException("U3D chain depth.");
        var blocksData=new U3dBits(data,true);
        while (blocksData.Remaining!=0)
        {
            if (++blocks>250000) throw new InvalidDataException("U3D block count limit.");
            uint type=blocksData.Word();
            int size=blocksData.Count(data.Length),metadata=blocksData.Count(data.Length);
            var b=new U3dBits(blocksData.Bytes(size),plain);
            blocksData.Align();
            blocksData.Bytes(metadata);
            blocksData.Align();
            if (blocks==1)
            {
                if (type!=0x00443355) throw new InvalidDataException("Invalid U3D signature.");
                b.Word();
                uint profile=b.Word();
                plain=(profile&4)!=0;
                b.Count(data.Length);
                if (b.Word()!=data.Length || b.Word()!=0 || b.Word()!=106)
                    throw new InvalidDataException("Unsupported U3D size or encoding.");
                continue;
            }
            if ((type>>8)!=0xffffff) { warnings.Add("Unknown U3D block."); continue; }
            int kind=(int)(type&255);
            if (kind==0x15) continue;
            if (kind==0x12) { warnings.Add("External U3D reference is inactive."); continue; }
            if (kind is not (0x14 or >=0x21 and <=0x24 or 0x31 or 0x36 or 0x37 or 0x3b or 0x3c or 0x3e or 0x3f
                or 0x42 or 0x43 or 0x44 or 0x45 or 0x46 or >=0x51 and <=0x56 or 0x5c))
            {
                warnings.Add($"Unsupported U3D block {kind:x2}.");
                continue;
            }
            string name=b.Name();
            Charge(name.Length+1);
            switch (kind)
            {
                case 0x14:
                    int palette=b.Count(2);
                    uint flags=b.Word();
                    if ((flags&1)!=0) b.Bytes(16);
                    if ((flags&2)!=0) b.Bytes(24);
                    b.Align();
                    b.Count(250000);
                    Blocks(b.Bytes(b.Remaining),palette,depth+1);
                    break;
                case >=0x21 and <=0x24:
                    int count=b.Count(50000);
                    Charge(count*16);
                    var parents=new (string,PdfMatrix3)[count];
                    for (int i=0;i<count;i++) parents[i]=(b.Name(),b.Matrix());
                    var resource=kind==0x21 ? "" : b.Name();
                    int sides=kind==0x22 ? b.Count(3) : 3;
                    nodes[name]=new(name,resource,sides,kind,parents);
                    if (kind==0x24)
                    {
                        uint projection=b.Word()&6;
                        double near=b.Real(),far=b.Real(),angle=b.Real();
                        cameras[name]=new(projection!=2,false,Math.Max(0,near),far>near ? far : null,
                            angle is >0 and <180 ? angle : 90,null,"H",projection==2 && angle>0 ? 1/angle : 1);
                    }
                    break;
                case 0x42:
                    b.Word();
                    var subdiv=new Division(b.Word(),b.Count(64),b.Real(),b.Real());
                    if ((subdiv.Flags&1)!=0) divisions[name]=subdiv;
                    break;
                case 0x43: Animation(name,b); break;
                case 0x44: Weights(name,b); break;
                case 0x56: Motion(name,b); break;
                case 0x45:
                    b.Word(); b.Word();
                    var uses=new string[b.Count(65536)];
                    Charge(uses.Length);
                    for (int i=0;i<uses.Length;i++)
                    {
                        int shaders=b.Count(4096);
                        Charge(shaders);
                        uses[i]=shaders==0 ? "" : b.Name();
                        for (int j=1;j<shaders;j++) b.Name();
                        if (shaders>1) warnings.Add("Multiple U3D shader passes.");
                    }
                    bindings[(name,chain)]=uses;
                    break;
                case 0x51:
                    if ((b.Word()&1)==0) break;
                    int light=b.Byte();
                    var color=b.Quad();
                    var attenuation=b.Point();
                    double cone=b.Real(),intensity=b.Real();
                    lights[name]=new(light,color*intensity,attenuation,cone);
                    break;
                case 0x53: shaders[name]=ShaderData(b); break;
                case 0x55: TextureData(name,b); break;
                case 0x5c: ImageBytes(name,b); break;
                case 0x54:
                    uint mask=b.Word();
                    b.Point(); var diffuse=b.Point();
                    b.Point(); var emissive=b.Point();
                    b.Real(); double alpha=b.Real();
                    materials[name]=new((mask&2)!=0 ? diffuse : PdfPoint3.White*.75,(mask&8)!=0 ? emissive : default,
                        (mask&32)!=0 ? Math.Clamp(alpha,0,1) : 1);
                    break;
                case 0x31 or 0x36 or 0x37:
                    models[name]=Declaration(b,kind);
                    break;
                case 0x3b: Base(b,models[name]); break;
                case 0x3c: Refine(b,models[name]); break;
                case 0x3e or 0x3f: Primitives(b,models[name]); break;
                case 0x46 or 0x52: break;
                default: warnings.Add($"Unsupported U3D block {kind:x2}."); break;
            }
        }
    }
}
