using System.Buffers.Binary;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace FreeSlate.Pdf;

// ISO 32000, 7.5.7. Never recycle old numbers for object-stream members.
// Serialize their plaintext values without individual string encryption.
// The caller applies the normal stream filter to each finished container.
sealed class ObjectStreamWriter
{
    const int Members = 100;
    const int GroupBytes = 1 << 20;
    internal readonly Dictionary<int,(int Container,int Slot)> Locations = [];

    // Compact, the values are written without a line for each entry.
    internal ObjectStreamWriter(ObjectPlan plan,CancellationToken token,bool compact = false)
    {
        int initialCount=plan.Added.Count;
        var ids=new List<int>(Members);
        using var data=new MemoryStream();
        using var values=new MemoryStream();
        var header=new StringBuilder();
        Reference? parent=null;
        long remaining=PdfFile.Limit;
        void Flush()
        {
            if (ids.Count==0) return;
            var pairs=Encoding.ASCII.GetBytes(header.ToString());
            var raw=new byte[checked(pairs.Length+(int)data.Length)];
            pairs.CopyTo(raw,0);
            data.GetBuffer().AsSpan(0,(int)data.Length).CopyTo(raw.AsSpan(pairs.Length));
            var block=new Dict
            {
                ["Type"]="ObjStm", ["N"]=ids.Count, ["First"]=pairs.Length, ["Filter"]="FlateDecode",
                Stream=FilterWriter.Encode(raw,[new("FlateDecode")],token)
            };
            if (parent!=null) block["Extends"]=parent.Value;
            parent=plan.Add(block);
            for (int i=0;i<ids.Count;i++) Locations.Add(ids[i],(parent.Value.Id,i));
            ids.Clear();
            data.SetLength(0);
            header.Clear();
        }
        for (int i=0;i<initialCount;i++)
        {
            token.ThrowIfCancellationRequested();
            object? item=plan.Added[i];
            if (item is Dict d)
            {
                // Leave bootstrap data, signature content and their byte
                // ranges independently addressable, even on clear output.
                if (d.Stream!=null || d.Get("Type") is "XRef" or "Catalog" or "ObjStm" or "Sig" or "DocTimeStamp" ||
                    d.Get("ByteRange")!=null || d.Get("Linearized")!=null ||
                    d.Get("Filter") is "Standard" or "Adobe.PubSec") continue;
            }
            else if (item is not (object?[] or byte[])) continue;
            values.SetLength(0);
            new PdfFile.ValueWriter(values,whole:compact).Write(item);
            if (values.Length>=GroupBytes) continue;
            if ((remaining-=values.Length+1)<0) throw new InvalidDataException("Object stream data limit.");
            if (ids.Count==Members || data.Length+values.Length+1>GroupBytes) Flush();
            int id=plan.First+i;
            header.Append(CultureInfo.InvariantCulture,$"{id} {data.Length} ");
            ids.Add(id);
            values.WriteTo(data);
            data.WriteByte(10);
        }
        Flush();
    }

    internal static void Record(Span<byte> row,int type,int offset,int generation)
    {
        row[0]=checked((byte)type);
        BinaryPrimitives.WriteInt32BigEndian(row[1..],offset);
        BinaryPrimitives.WriteUInt16BigEndian(row[5..],checked((ushort)generation));
    }

    // Complete initial directory including object zero and its own address.
    internal void WriteIndex(MemoryStream output,int[] addresses,Reference root,CancellationToken token)
    {
        int self=addresses.Length;
        var raw=new byte[checked((self+1)*7)];
        Record(raw,0,0,65535);
        for (int id=1;id<self;id++)
        {
            token.ThrowIfCancellationRequested();
            var row=raw.AsSpan(7*id,7);
            if (Locations.TryGetValue(id,out var slot)) Record(row,2,slot.Container,slot.Slot);
            else Record(row,1,addresses[id],0);
        }
        Record(raw.AsSpan(7*self),1,checked((int)output.Length),0);
        byte[] permanent=RandomNumberGenerator.GetBytes(16);
        var index=new Dict
        {
            ["Type"]="XRef", ["Root"]=root, ["Size"]=self+1, ["W"]=new object[] { 1,4,2 },
            ["ID"]=new object[] { permanent,permanent }, ["Filter"]="FlateDecode",
            Stream=FilterWriter.Encode(raw,[new("FlateDecode")],token)
        };
        output.Write(Encoding.ASCII.GetBytes(FormattableString.Invariant($"{self} 0 obj\n")));
        ObjectPlan.WriteObject(output,index);
    }
}
