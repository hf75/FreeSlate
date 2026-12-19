using System.Buffers.Binary;
using System.IO.Compression;

namespace FreeSlate.Pdf;

sealed partial class PrcReader
{
    sealed record Appearance(PdfPoint3 Color,double Opacity,int Flags=0,
        PdfPoint3 Emissive=default,Mapping? Texture=null);
    sealed record Mapping(PdfArtworkTexture Image,int Repeat,int Mode,double Intensity,TextureMatrix? Matrix);

    // PRC_TYPE_GRAPH_TextureTransformation stores a two-dimensional
    // transformation directly, without a PRC coordinate-system tag.
    readonly record struct TextureMatrix(bool InvertU,bool InvertV,PdfPoint3 Origin,
        PdfPoint3 X,PdfPoint3 Y,PdfPoint3 Homogeneous)
    {
        internal PdfPoint3 Apply(PdfPoint3 p)
        {
            double u=InvertU?1-p.X:p.X, v=InvertV?1-p.Y:p.Y;
            double w=Homogeneous.X*u+Homogeneous.Y*v+Homogeneous.Z;
            var position=(Origin+X*u+Y*v)*(1/w);
            if (!position.Finite) throw new InvalidDataException("Invalid PRC texture projection.");
            return position;
        }

        internal static TextureMatrix? Read(PrcBits b)
        {
            b.Expect(713);
            bool iu=b.Bit(),iv=b.Bit();
            if (!b.Bit()) throw new NotSupportedException("Three-dimensional PRC texture matrix.");
            uint mask=b.Get(8);
            if ((mask&128)!=0) throw new NotSupportedException("Unknown PRC texture matrix.");
            if (!iu && !iv && mask==0) return null;
            PdfPoint3 Pair() => new(b.Number(),b.Number(),0);
            var origin=(mask&1)!=0?Pair():default;
            PdfPoint3 x=new(1,0,0),y=new(0,1,0);
            if ((mask&34)!=0) { x=Pair(); y=Pair(); }
            if ((mask&4)!=0) y*=-1;
            if ((mask&16)!=0) { x*=b.Number(); y*=b.Number(); }
            else if ((mask&8)!=0) { double s=b.Number(); x*=s; y*=s; }
            var last=(mask&64)!=0?b.Point():new PdfPoint3(0,0,1);
            return new(iu,iv,origin,x,y,last);
        }
    }
    readonly Dictionary<List<PdfArtworkMesh>,int[]> faceStyles=[];
    readonly Dictionary<List<PdfArtworkMesh>,int[]> triangleStyles=[];
    readonly Dictionary<List<PdfArtworkMesh>,int[]> triangleFaces=[];
    int decodedPixels=16_000_000;

    static List<ReadOnlyMemory<byte>> Pictures(byte[] data,int at,int end)
    {
        int n=Header(data,at);
        if (n is <0 or >16384) throw new InvalidDataException("Invalid PRC picture count.");
        at+=4;
        List<ReadOnlyMemory<byte>> result=[];
        for (int i=0;i<n;i++)
        {
            int length=Header(data,at);
            at+=4;
            if (length<0 || length>end-at) throw new InvalidDataException("Invalid PRC image offset.");
            result.Add(data.AsMemory(at,length));
            at+=length;
        }
        return result;
    }

    PdfArtworkTexture Picture(ReadOnlyMemory<byte> source,int type,int w,int h)
    {
        if (type==0 && source.Length>=24)
        {
            w=BinaryPrimitives.ReadInt32BigEndian(source.Span[16..]);
            h=BinaryPrimitives.ReadInt32BigEndian(source.Span[20..]);
        }
        else if (type==1 && Dct.Describe(source.Span) is { } info)
        {
            w=info.Width; h=info.Height;
        }
        if (w<=0 || h<=0 || (long)w*h>decodedPixels)
            throw new InvalidDataException("PRC image size limit.");
        decodedPixels-=w*h;
        int n;
        byte[] raw;
        if (type==0) raw=U3dReader.ReadPng(source.ToArray(),w,h,out n);
        else if (type==1) raw=Dct.Decode(source.ToArray(),w,h,-1,out n,out _);
        else
        {
            n=type switch {2=>3,3=>4,4=>1,5=>2,_=>throw new NotSupportedException("PRC picture format.")};
            if (source.Length==w*h*n) raw=source.ToArray();
            else
            {
                using var input=new MemoryStream(source.ToArray());
                using var z=new ZLibStream(input,CompressionMode.Decompress);
                raw=new byte[w*h*n];
                z.ReadExactly(raw);
                if (z.ReadByte()!=-1) throw new InvalidDataException("Trailing PRC picture data.");
            }
        }
        if (n is <1 or >4 || raw.Length!=w*h*n) throw new InvalidDataException("PRC picture size mismatch.");
        byte[] rgba=new byte[w*h*4];
        for (int i=0,j=0;i<rgba.Length;i+=4,j+=n)
        {
            rgba[i]=raw[j];
            rgba[i+1]=raw[n<3?j:j+1];
            rgba[i+2]=raw[n<3?j:j+2];
            rgba[i+3]=n is 2 or 4?raw[j+n-1]:(byte)255;
        }
        return new(w,h,rgba);
    }

    void Globals(PrcBits b,Structure structure,List<ReadOnlyMemory<byte>> embedded)
    {
        var fields=new Fields(b,structure);
        fields.Schemas();
        b.Expect(303);
        fields.Base();
        int references=b.Count(4096);
        for (int i=0;i<references;i++) _=new Id(b);
        b.Number(); b.Number();
        b.Text();
        if (b.UInt()!=0) throw new NotSupportedException("PRC markup fonts.");
        var colors=new PdfPoint3[b.Count(65535)];
        for (int i=0;i<colors.Length;i++) colors[i]=b.Point();
        PdfPoint3 Color(int n,PdfPoint3 fallback=default) => n==0?fallback:At(colors,n-1);
        var images=new PdfArtworkTexture?[b.Count(16384)+1];
        for (int i=1;i<images.Length;i++)
        {
            b.Expect(703);
            fields.Base();
            int format=b.Count(255), id=b.Count(embedded.Count);
            int w=b.Count(int.MaxValue), h=b.Count(int.MaxValue);
            if (id==0) continue;
            try { images[i]=Picture(embedded[id-1],format,w,h); }
            catch (Exception ex) when (ex is NotSupportedException or InvalidDataException or EndOfStreamException)
            {
                warnings.Add("Unsupported or damaged PRC picture.");
            }
        }

        var maps=new Mapping?[b.Count(65535)+1];
        for (int i=1;i<maps.Length;i++)
        {
            b.Expect(712);
            fields.Base(true);
            int id=b.Count(images.Length-1);
            if (b.Get(8)!=2) throw new NotSupportedException("PRC texture dimensions.");
            if (b.UInt()==3)
            {
                b.UInt();
                if (b.Bit()) Transform(b);
            }
            b.UInt();
            double intensity=b.Count(1)>0?b.Number():1;
            if (b.Count(1)>0) b.Get(8);
            uint fn=b.UInt();
            if (fn==4) { b.Point(); b.Number(); }
            b.UInt(); b.UInt();
            int mode=(int)b.Get(8);
            if ((mode&2)!=0) { b.UInt(); b.Number(); }
            int repeat=(b.UInt() is 1 or 2 ? 1:0) | (b.UInt() is 1 or 2 ? 2:0);
            var matrix=b.Bit()?TextureMatrix.Read(b):null;
            if (images[id] is { } image)
                maps[i]=new(image,repeat,fn switch { 2=>2,3 or 4=>3,_=>0 },intensity,matrix);
        }

        var materials=new Appearance[b.Count(65535)+1];
        materials[0]=new(DefaultColor,1);
        var links=new (int Target,int Map)[materials.Length];
        for (int i=1;i<materials.Length;i++)
        {
            uint kind=b.UInt();
            fields.Base(true);
            if (kind==711)
            {
                int id=b.Count(materials.Length-1), map=b.Count(maps.Length-1);
                int next=b.Count(65535), channel=b.Count(64);
                if (next!=0 || channel>1) warnings.Add("Using the first PRC diffuse texture layer.");
                links[i]=(id,map);
            }
            else if (kind==702)
            {
                b.UInt();
                var color=Color(b.Count(),DefaultColor);
                var emission=Color(b.Count());
                b.UInt();
                b.Number(); b.Number();
                double opacity=b.Number();
                b.Number(); b.Number();
                materials[i]=new(color,opacity,Emissive:emission);
            }
            else throw new NotSupportedException("PRC material type.");
        }
        Appearance Resolve(int id,int level)
        {
            if (level>32) throw new InvalidDataException("Cyclic PRC material.");
            var entry=links[id];
            return materials[id]??=Resolve(entry.Target,level+1) with { Texture=maps[entry.Map] };
        }
        for (int i=1;i<materials.Length;i++) Resolve(i,0);
        int patterns=b.Count(65535);
        for (int i=0;i<patterns;i++)
        {
            b.Expect(721);
            fields.Base(true);
            int dashes=b.Count(65535);
            for (int j=0;j<dashes;j++) b.Number();
            b.Number(); b.Bit();
        }
        int styles=b.Count(65535);
        for (int i=0;i<styles;i++)
        {
            b.Expect(701);
            fields.Base(true);
            b.Number(); b.Bit(); b.UInt();
            var paint=b.Bit()?materials[b.Count(materials.Length-1)]:new(Color(b.Count(),DefaultColor),1);
            double opacity=b.Bit()?b.Get(8)/255d:paint.Opacity;
            int flags=b.Bit()?(int)b.Get(8):0;
            if (b.Bit()) b.Get(8);
            if (b.Bit()) b.Get(8);
            structure.Styles.Add(paint with { Opacity=opacity, Flags=flags });
        }
        if (b.UInt()!=0) throw new NotSupportedException("PRC fill patterns.");
        int frames=b.Count(65535);
        for (int i=0;i<frames;i++) structure.Coordinates.Add(Representation(b,fields,0).Matrix);
    }

    static Appearance? Paint(Structure s,int index)
        => index>0 && index<s.Styles.Count ? s.Styles[index] : null;

    IReadOnlyList<PdfArtworkMesh> Style(Structure owner,List<PdfArtworkMesh> meshes,Appearance? parent,
        Item item,Dictionary<(int,int,int),Label> overrides)
    {
        if ((work-=meshes.Count)<0) throw new InvalidDataException("PRC instance limit.");
        var result=new PdfArtworkMesh[meshes.Count];
        faceStyles.TryGetValue(meshes,out var styles);
        for (int i=0;i<meshes.Count;i++)
        {
            var m=meshes[i];
            var style=styles!=null && i<styles.Length ? Paint(owner,styles[i])??parent : parent;
            bool compressed=triangleFaces.TryGetValue(meshes,out var faces);
            if (!compressed && overrides.TryGetValue((item.Context,item.Body,i),out var replacement))
                style=Inherit(owner,replacement,style);
            if (compressed && overrides.Count!=0 || triangleStyles.ContainsKey(meshes))
            {
                triangleStyles.TryGetValue(meshes,out var ids);
                ids??=new int[faces!.Length];
                if (overrides.Count!=0)
                {
                    ids=ids.ToArray();
                    for (int k=0;k<ids.Length;k++)
                        if (overrides.TryGetValue((item.Context,item.Body,faces![k]),out var label))
                            ids[k]=label.Style;
                }
                if ((work-=ids.Length)<0) throw new InvalidDataException("PRC instance style limit.");
                if (ids.All(x=>x==ids[0])) style=Paint(owner,ids[0])??style;
                else if (m.Colors.Count==0)
                {
                    var color=new PdfPoint3[m.Positions.Count];
                    var opacity=new double[color.Length];
                    for (int j=0;j<m.Indices.Count;j++)
                    {
                        var face=Paint(owner,ids[j/3])??style;
                        color[m.Indices[j]]=face?.Color??DefaultColor;
                        opacity[m.Indices[j]]=face?.Opacity??1;
                    }
                    m=m with { Colors=color, Alpha=opacity };
                }
            }
            if (style!=null)
            {
                int flags=style.Flags;
                m=m with { Diffuse=style.Color, Opacity=m.Alpha.Count>0?1:style.Opacity, Emissive=style.Emissive,
                    Lit=m.Lit && (flags&8)==0, Sides=(flags&1)==0?3:3^((flags>>1)&3) };
                if (style.Texture is { } map && m.TexCoords.Count>0)
                {
                    if (map.Matrix is { } matrix)
                    {
                        if ((work-=m.TexCoords.Count)<0) throw new InvalidDataException("PRC texture coordinate limit.");
                        m=m with { TexCoords=m.TexCoords.Select(matrix.Apply).ToArray() };
                    }
                    m=m with { Layers=[new(map.Image,m.TexCoords,map.Mode,map.Intensity,null,map.Repeat,true)] };
                }
            }
            result[i]=m;
        }
        return result;
    }
}
