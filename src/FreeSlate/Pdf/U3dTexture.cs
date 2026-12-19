using System.Buffers.Binary;
using System.IO.Compression;

namespace FreeSlate.Pdf;

sealed partial class U3dReader
{
    sealed record Texture(string Name,double Gain,int Blend,double? Factor,int Mode,PdfMatrix3 Map,
        PdfMatrix3 Wrap,int Repeat,bool Alpha);
    sealed record Plane(int Codec,int Channels,int Size)
    {
        public readonly MemoryStream Data=new();
    }
    sealed record Image(int Width,int Height,Plane[] Planes)
    {
        public PdfArtworkTexture? Result;
    }
    readonly Dictionary<string,Image> images=[];

    static Shader ShaderData(U3dBits b)
    {
        int flags=(int)b.Word();
        b.Bytes(16);
        uint channels=b.Word(),alpha=b.Word();
        string material=b.Name();
        var textures=new List<Texture>();
        for (int i=0;i<8;i++)
        {
            if ((channels&(1<<i))==0) continue;
            string name=b.Name();
            double intensity=b.Real();
            int blend=b.Byte(),source=b.Byte();
            double factor=b.Real();
            int mode=b.Byte();
            var transform=b.Matrix();
            var wrap=b.Matrix();
            int repeat=b.Byte();
            textures.Add(new(name,intensity,blend,source==1 ? factor : null,mode,transform,wrap,repeat,
                (alpha&(1<<i))!=0));
        }
        return new(material,flags,textures.ToArray());
    }

    void TextureData(string name,U3dBits b)
    {
        int height=b.Count(32768),width=b.Count(32768);
        if (width==0 || height==0) throw new InvalidDataException("Invalid U3D texture dimensions.");
        Charge(width*(long)height);
        b.Byte();
        var planes=new Plane[b.Count(5)];
        for (int i=0;i<planes.Length;i++)
        {
            int codec=b.Byte(),channels=b.Byte();
            if ((b.Short()&1)==0) planes[i]=new(codec,channels,b.Count(64*1024*1024));
            else
            {
                warnings.Add("External U3D texture is inactive.");
                planes[i]=new(codec,channels,0);
                int urls=b.Count(1024);
                for (int j=0;j<urls;j++) b.Name();
            }
        }
        images[name]=new(width,height,planes);
    }

    void ImageBytes(string name,U3dBits b)
    {
        if (!images.TryGetValue(name,out var image)) throw new InvalidDataException("Undeclared U3D texture.");
        var plane=image.Planes[b.Count(image.Planes.Length-1)];
        if (b.Remaining>plane.Size-plane.Data.Length) throw new InvalidDataException("Oversized U3D texture.");
        plane.Data.Write(b.Bytes(b.Remaining).Span);
    }

    static PdfArtworkTexture DecodeImage(Image image)
    {
        if (image.Result!=null) return image.Result;
        int w=image.Width,h=image.Height;
        byte[] rgba=new byte[w*h*4];
        Array.Fill(rgba,(byte)255);
        foreach (var plane in image.Planes)
        {
            if (plane.Size==0) continue;
            if (plane.Data.Length!=plane.Size) throw new InvalidDataException("Truncated U3D texture.");
            var bytes=plane.Data.ToArray();
            int n;
            byte[] data;
            if (plane.Codec is 1 or 3) data=Dct.Decode(bytes,w,h,-1,out n,out _);
            else if (plane.Codec==2) data=ReadPng(bytes,w,h,out n);
            else if (plane.Codec==4 && Html.Tiff.Info(bytes) is var info && info.Width==w && info.Height==h &&
                Html.Tiff.Decode(bytes) is { } result) { data=result.Rgba; n=4; }
            else throw new NotSupportedException("Unsupported U3D texture encoding.");
            if (n is <1 or >4 || data.Length!=w*h*n) throw new InvalidDataException("Invalid U3D texture plane.");
            int mask=plane.Channels;
            for (int i=0,j=0;i<rgba.Length;i+=4,j+=n)
            {
                if ((mask&24)!=0) rgba[i]=data[j];
                if ((mask&20)!=0) rgba[i+1]=data[j+(n>=3 ? 1 : 0)];
                if ((mask&18)!=0) rgba[i+2]=data[j+(n>=3 ? 2 : 0)];
                if ((mask&1)!=0) rgba[i+3]=data[j+n-1];
            }
        }
        return image.Result=new(w,h,rgba);
    }

    // PNG continuation images may carry a single opacity plane. Keep bytes
    // in the source space until all the colour and alpha planes are present.
    internal static byte[] ReadPng(byte[] bytes,int width,int height,out int stride)
    {
        if (bytes.Length<45 || bytes[0]!=137 || !bytes.AsSpan(1,15).SequenceEqual("PNG\r\n\x1a\n\0\0\0\rIHDR"u8) ||
            BinaryPrimitives.ReadInt32BigEndian(bytes.AsSpan(16))!=width ||
            BinaryPrimitives.ReadInt32BigEndian(bytes.AsSpan(20))!=height || bytes[24]!=8 ||
            bytes[26]!=0 || bytes[27]!=0 || bytes[28]!=0)
            throw new NotSupportedException("Unsupported U3D PNG header.");
        int n=stride=bytes[25] switch
        {
            0 or 3=>1, 2=>3,4=>2,6=>4,_=>throw new NotSupportedException("Unsupported U3D PNG channels.")
        };
        using var buffer=new MemoryStream();
        ReadOnlySpan<byte> table=default,alpha=default;
        for (int pos=33;pos<=bytes.Length-12;)
        {
            int length=BinaryPrimitives.ReadInt32BigEndian(bytes.AsSpan(pos));
            if ((uint)length>bytes.Length-pos-12) throw new InvalidDataException("Short U3D PNG.");
            var name=bytes.AsSpan(pos+4,4);
            var part=bytes.AsSpan(pos+8,length);
            if (name.SequenceEqual("IDAT"u8)) buffer.Write(part);
            else if (name.SequenceEqual("PLTE"u8)) table=part;
            else if (name.SequenceEqual("tRNS"u8)) alpha=part;
            else if (name.SequenceEqual("IEND"u8)) break;
            pos+=length+12;
        }
        buffer.Position=0;
        using var z=new ZLibStream(buffer,CompressionMode.Decompress);
        int row=checked(width*n);
        byte[] pixels=new byte[checked(height*row)];
        for (int y=0;y<height;y++)
        {
            int tag=z.ReadByte();
            if ((uint)tag>4) throw new InvalidDataException("Invalid U3D PNG predictor.");
            z.ReadExactly(pixels.AsSpan(y*row,row));
            if (tag==0) continue;
            for (int x=0;x<row;x++)
            {
                int i=y*row+x;
                int a=x>=n ? pixels[i-n] : 0,b=y>0 ? pixels[i-row] : 0,c=x>=n && y>0 ? pixels[i-row-n] : 0;
                int p=Math.Abs(b-c),q=Math.Abs(a-c),r=Math.Abs(a+b-2*c);
                int offset=tag switch
                {
                    1=>a,2=>b,3=>(a+b)/2,_=>p<=q && p<=r ? a : q<=r ? b : c
                };
                pixels[i]=unchecked((byte)(pixels[i]+offset));
            }
        }
        if (z.ReadByte()!=-1) throw new InvalidDataException("Long U3D PNG.");
        if (bytes[25]!=3) return pixels;
        stride=4;
        byte[] result=new byte[pixels.Length*4];
        for (int i=0;i<pixels.Length;i++)
        {
            int p=pixels[i];
            if (table.Length<3*p+3) throw new InvalidDataException("U3D PNG palette index.");
            table.Slice(3*p,3).CopyTo(result.AsSpan(i*4));
            result[4*i+3]=p<alpha.Length ? alpha[p] : (byte)255;
        }
        return result;
    }

    IReadOnlyList<PdfArtworkLayer> Layers(Shader? shader,List<PdfPoint3> xyz,List<PdfPoint3>[] uv)
    {
        if (shader==null) return [];
        var result=new List<PdfArtworkLayer>();
        for (int i=0;i<shader.Textures.Length;i++)
        {
            var t=shader.Textures[i];
            if (!images.TryGetValue(t.Name,out var image)) { warnings.Add("Missing U3D texture."); continue; }
            var tex=DecodeImage(image);
            var map=new PdfPoint3[xyz.Count];
            Charge(map.Length);
            var wrap=t.Mode is >=1 and <=3 ? t.Wrap.Inverse() : PdfMatrix3.Identity;
            for (int k=0;k<map.Length;k++)
            {
                var p=wrap.Point(xyz[k]);
                var uvw=t.Mode switch
                {
                    1=>new PdfPoint3(p.X,p.Y,0),
                    2=>new(.5+Math.Atan2(p.Y,p.X)/(Math.PI*2),p.Z,0),
                    3=>new(.5+Math.Atan2(p.Y,p.X)/(Math.PI*2),.5+Math.Asin(Math.Clamp(p.Normal.Z,-1,1))/Math.PI,0),
                    _=>uv.ElementAtOrDefault(i)?.ElementAtOrDefault(k) ?? default
                };
                map[k]=t.Map.Point(uvw);
            }
            result.Add(new(tex,Array.AsReadOnly(map),t.Blend,t.Gain,t.Factor,t.Repeat,t.Alpha));
        }
        return result.AsReadOnly();
    }
}
