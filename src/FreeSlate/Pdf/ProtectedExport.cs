using System.Globalization;
using System.Security.Cryptography;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Called only on the newly created static revision. Never reinterpret
    // an arbitrary input file as unsigned or change its encryption in place.
    internal static void ProtectStatic(MemoryStream plain,Stream destination,string version,
        string userPassword,string ownerPassword,PdfCopyPermissions permissions,CancellationToken token) =>
        WriteProtected(plain,destination,version,token,
            (source,id,emit)=>Security.ProtectNew(source,id,userPassword,ownerPassword,permissions,emit));

    internal static void ProtectStatic(MemoryStream plain,Stream destination,string version,
        IReadOnlyList<PdfRecipientAccess> recipients,CancellationToken token) =>
        WriteProtected(plain,destination,version,token,
            (source,_,emit)=>Security.ProtectRecipients(source,recipients,token,emit));

    static void WriteProtected(MemoryStream plain,Stream destination,string version,CancellationToken token,
        Action<PdfFile,byte[],Action<Security,Dict>> configure)
    {
        token.ThrowIfCancellationRequested();
        if (plain.Length > Limit) throw new InvalidDataException("PDF protected copy limit.");
        // Shrinking a MemoryStream allocates a different array. Clear the
        // previous backing array too once parsing can use the exact-length file.
        if (plain.Capacity != plain.Length)
        {
            var previous = plain.GetBuffer();
            plain.Capacity = (int)plain.Length;
            CryptographicOperations.ZeroMemory(previous);
        }
        var source = new PdfFile(plain.GetBuffer(),null,null);
        if (source.Version != version || version is not ("1.7" or "2.0") ||
            source.IsEncrypted || source.visited.Count!=1 || source.lastTableTrailer<0 ||
            source.trailer.Get("Root") is not Reference || source.trailer.Get("Prev")!=null ||
            source.trailer.Get("XRefStm")!=null || source.Warnings.Count!=0 ||
            source.FileId() is not [byte[] { Length:16 } id, byte[] { Length:16 } copy] ||
            !CryptographicOperations.FixedTimeEquals(id,copy))
            throw new InvalidDataException("Unexpected static export format.");
        int count = (int)source.Num(source.trailer.Get("Size"));
        if (count is <=1 or >=2_000_000 || source.index.Count!=count)
            throw new InvalidDataException("Unexpected static export object count.");

        using var buffer = new MemoryStream();
        var writer = new ValueWriter(buffer);
        void Ascii(FormattableString s) => writer.Ascii(s.ToString(CultureInfo.InvariantCulture));
        int[] offsets = new int[count+1];
        Ascii($"%PDF-{version}\n%");
        buffer.Write([0xd3,0xeb,0xe9,0xe1,10]);
        configure(source,id,(security,settings) =>
        {
            for (int n=1; n<count; n++)
            {
                token.ThrowIfCancellationRequested();
                if (!source.index.TryGetValue(n,out var address) || address.Container!=0 || address.Generation!=0)
                    throw new InvalidDataException("Unexpected static export index.");
                if (address.Offset<0) continue;
                var r = new Reference(n,0);
                var value = source.Resolve(r);
                if (value is Dict dict && (dict.Get("Type") is "ObjStm" or "XRef" ||
                    dict.Stream!=null && (dict.Get("F")!=null || dict.ExplicitCryptFilter!=null)))
                    throw new InvalidDataException("Unexpected protected export stream.");
                offsets[n] = checked((int)buffer.Length);
                Ascii($"{n} 0 obj\n");
                ObjectPlan.WriteObject(buffer,value,
                    data => security.EncryptString(data,r),
                    data => security.EncryptStream(data,r,null,false));
                if (value is Dict { Stream:{ } raw }) CryptographicOperations.ZeroMemory(raw);
                source.cache.Remove(n);
            }
            // The encryption dictionary, trailer IDs and xref are always clear.
            offsets[count] = checked((int)buffer.Length);
            Ascii($"{count} 0 obj\n");
            ObjectPlan.WriteObject(buffer,settings);
        });
        if (source.Warnings.Count!=0)
            throw new InvalidDataException("Unexpected repaired static export.");
        long start = buffer.Length;
        int next = 0;
        for (int n=count; n>=0; n--)
            if (offsets[n]==0) { offsets[n]=-next; next=n; }
        Ascii($"xref\n0 {count+1}\n");
        for (int n=0; n<=count; n++)
        {
            if ((n&1023)==0) token.ThrowIfCancellationRequested();
            int address = offsets[n];
            if (address>0) Ascii($"{address:D10} 00000 n \n");
            else Ascii($"{-address:D10} {(n==0 ? 65535 : 0):D5} f \n");
        }
        var trailer = ObjectPlan.Copy(source.trailer);
        trailer["Size"] = count+1;
        trailer["Encrypt"] = new Reference(count,0);
        writer.Ascii("trailer\n");
        writer.Write(trailer);
        Ascii($"\nstartxref\n{start}\n%%EOF\n");
        token.ThrowIfCancellationRequested();
        buffer.WriteTo(destination);
    }
}
