using System.Globalization;
using System.Security.Cryptography;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // One contiguous, generation-zero directory. Both identifiers are
    // generated once for the new file and the destination is touched last.
    static void WriteStandalone(Stream destination,ObjectPlan objects,Reference root,string version,ObjectStreamWriter? packed,CancellationToken token,
        Action<ReadOnlyMemory<byte>>? inspect=null)
    {
        using var buffer=new MemoryStream();
        var writer=new PdfFile.ValueWriter(buffer);
        void Ascii(FormattableString s) => writer.Ascii(s.ToString(CultureInfo.InvariantCulture));
        Ascii($"%PDF-{version}\n%");
        buffer.Write([0xd3,0xeb,0xe9,0xe1,10]);
        int[] offsets=new int[objects.Size];
        for (int id=1;id<offsets.Length;id++)
        {
            token.ThrowIfCancellationRequested();
            if (packed?.Locations.ContainsKey(id)==true) continue;
            offsets[id]=checked((int)buffer.Length);
            Ascii($"{id} 0 obj\n");
            ObjectPlan.WriteObject(buffer,objects.Added[id-1]);
        }
        long start=buffer.Length;
        if (packed!=null) packed.WriteIndex(buffer,offsets,root,token);
        else
        {
            Ascii($"xref\n0 {objects.Size}\n0000000000 65535 f \n");
            for (int id=1;id<offsets.Length;id++) Ascii($"{offsets[id]:D10} 00000 n \n");
            string identifier=Convert.ToHexString(RandomNumberGenerator.GetBytes(16));
            Ascii($"trailer\n<< /Size {objects.Size} /Root {root.Id} 0 R /ID [<{identifier}> <{identifier}>] >>\n");
        }
        Ascii($"startxref\n{start}\n%%EOF\n");
        token.ThrowIfCancellationRequested();
        if (inspect!=null)
        {
            inspect(buffer.GetBuffer().AsMemory(0,checked((int)buffer.Length)));
            token.ThrowIfCancellationRequested();
        }
        buffer.WriteTo(destination);
    }
}
