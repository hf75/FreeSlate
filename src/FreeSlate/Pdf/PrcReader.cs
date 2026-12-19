using System.Buffers.Binary;
using System.IO.Compression;

namespace FreeSlate.Pdf;

// The PRC sections have independent zlib streams. Decode display geometry
// without executing user data or resolving linked files. Section boundaries
// and expansion budgets apply across all FileStructures in one stream.
sealed partial class PrcReader
{
    readonly List<PdfArtworkPart> parts=[];
    readonly HashSet<string> warnings=[];
    int expanded=128*1024*1024, vertices=4_000_000;
    static readonly PdfPoint3 DefaultColor=new(.77,.78,.8);

    static int Header(byte[] source,int at)
    {
        if (at<0 || at>source.Length-4) throw new InvalidDataException("Short PRC header.");
        return BinaryPrimitives.ReadInt32LittleEndian(source.AsSpan(at));
    }

    PrcBits Section(byte[] source,int start,int end)
    {
        if (start<0 || start>=end || end>source.Length) throw new InvalidDataException("Invalid PRC section.");
        using var buffer=new MemoryStream();
        using var compressed=new MemoryStream(source,start,end-start,false);
        using var z=new ZLibStream(compressed,CompressionMode.Decompress);
        byte[] chunk=new byte[32768];
        int n;
        while ((n=z.Read(chunk))!=0)
        {
            if ((expanded-=n)<0) throw new InvalidDataException("PRC decompression limit.");
            buffer.Write(chunk,0,n);
        }
        return new(buffer.ToArray());
    }

    internal PdfArtworkModel Read(byte[] data,bool sourcesOnly=false)
    {
        int count=Header(data,43);
        if (!data.AsSpan().StartsWith("PRC"u8) || count is <1 or >4096)
            throw new InvalidDataException("Invalid PRC container.");
        int directory=47, past=checked(directory+count*48);
        int startOfModel=Header(data,past), end=Header(data,past+4);
        if (end>data.Length || end<=startOfModel || startOfModel<=past)
            throw new InvalidDataException("Invalid PRC file size.");
        int previous=past+8;
        bool placed=!sourcesOnly;
        for (int file=0;file<count;file++,directory+=48)
        {
            if (Header(data,directory+20)!=6)
                throw new NotSupportedException("Unsupported PRC file structure.");
            int[] offsets=new int[6];
            for (int i=0;i<6;i++)
            {
                int at=Header(data,directory+24+i*4);
                if (at<previous || at>=startOfModel)
                    throw new InvalidDataException("Invalid PRC section directory.");
                offsets[i]=at;
                previous=at+1;
            }
            if (!data.AsSpan(offsets[0]).StartsWith("PRC"u8))
                throw new InvalidDataException("Missing PRC file structure header.");
            var structure=new Structure(new Id(data,directory),file);
            if (!structures.TryAdd(structure.Id,structure))
                throw new InvalidDataException("Duplicate PRC structure ID.");
            if (!sourcesOnly)
            {
                try
                {
                    var embedded=Pictures(data,offsets[0]+43,offsets[1]);
                    Globals(Section(data,offsets[1],offsets[2]),structure,embedded);
                    Hierarchy(Section(data,offsets[2],offsets[3]),structure);
                }
                catch (NotSupportedException ex)
                {
                    warnings.Add(ex.Message);
                    placed=false;
                }
            }
            var b=Section(data,offsets[3],offsets[4]);
            b.Expect(305);
            new Fields(b,structure).Base();
            int amount=b.Count(100000);
            for (int k=0;k<amount;k++)
            {
                var meshes=ReadEntity(b);
                structure.Tess.Add(meshes);
            }
            if (!sourcesOnly && structure.Groups.Count!=0)
            {
                try { ExactGeometry(Section(data,offsets[4],offsets[5]),structure); }
                catch (NotSupportedException ex) { warnings.Add(ex.Message); }
            }
        }
        if (placed)
        {
            foreach (var (id,root) in Model(Section(data,startOfModel,end)))
                ProductInstance(id,root-1,null,null,0,0);
        }
        else
        {
            if (!sourcesOnly) warnings.Add("Showing PRC tessellations without assembly placement.");
            Unplaced();
        }
        if (!parts.Any(p=>p.Meshes.Count!=0))
            throw new NotSupportedException("No renderable PRC artwork. Keeping the PDF appearance. "+string.Join(" ",warnings));
        var result=new PdfArtworkModel(parts) { Warnings=warnings.ToArray() };
        result.Validate();
        return result;
    }

    List<PdfArtworkMesh> ReadEntity(PrcBits bits) => bits.UInt() switch
    {
        172 => Faces(bits),
        173 => Compressed(bits),
        175 => Wires(bits),
        _ => throw new NotSupportedException("Unsupported PRC tessellation type.")
    };

    void Budget(int n)
    {
        if (n<0 || n>vertices) throw new InvalidDataException("PRC geometry limit.");
        vertices-=n;
    }

    static PdfPoint3[] Points(PrcBits b,int stride=3)
    {
        int n=b.Count(Math.Min(12_000_000,b.Available/2));
        if (n%stride!=0) throw new InvalidDataException("Incomplete PRC coordinate.");
        PdfPoint3[] result=new PdfPoint3[n/stride];
        for (int i=0;i<result.Length;i++) result[i]=new(b.Number(),b.Number(),stride==3?b.Number():0);
        return result;
    }
    static PdfPoint3 At(PdfPoint3[] array,int offset,int stride=3)
    {
        if (offset<0 || offset%stride!=0 || offset/stride>=array.Length)
            throw new InvalidDataException("Invalid PRC coordinate index.");
        return array[offset/stride];
    }
}
