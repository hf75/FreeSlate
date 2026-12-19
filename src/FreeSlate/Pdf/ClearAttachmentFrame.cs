using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

// One file specification, one indirect size shared by Length and Params.Size,
// one clear stream and a one-page cover. Build both edges with the normal
// typed writer. The attachment bytes never pass through an object buffer.
sealed class ClearAttachmentFrame
{
    const int FileSpec=1, Length=2, Embedded=3, Root=4, Pages=5, Page=6, Contents=7, Index=8;
    const int SizeWidth=19;
    const int EdgeBudget=8192;
    const string Stamp="'D:'yyyyMMddHHmmss'Z'";
    static readonly CultureInfo Culture=CultureInfo.InvariantCulture;
    readonly long[] offsets=new long[Index+1];
    readonly byte[] key;
    internal PdfUnencryptedAttachment Info { get; }
    internal byte[] Prefix { get; }
    internal int SizePosition { get; }

    internal static bool ValidName(string? name)=>CollectionNames.Valid(name) &&
        !string.IsNullOrWhiteSpace(name) && !name.Any(c=>char.IsControl(c) ||
            char.GetUnicodeCategory(c)==UnicodeCategory.Format);

    internal static bool ValidMedia(string? media)=>media is {Length:>0 and <=127} &&
        PdfFile.EmbeddedType(media,true);

    static byte[] PortableName(string name)
    {
        // Preserve the full text spelling in UF and the name tree. Use the
        // portable subset of 7.11.2.3 for older readers that only display F.
        int lastDot=name.LastIndexOf('.');
        var plain=new StringBuilder();
        for (int i=0;i<name.Length;)
        {
            Rune rune=Rune.GetRuneAt(name,i);
            plain.Append(rune.IsAscii && Rune.IsLetterOrDigit(rune) ? char.ToUpperInvariant((char)rune.Value) :
                i>0 && i==lastDot ? '.' : '_');
            i+=rune.Utf16SequenceLength;
        }
        return Encoding.ASCII.GetBytes(plain.ToString());
    }

    static Reference Ref(int id)=>new(id,0);
    static string Header(int id)=>FormattableString.Invariant($"{id} 0 obj\n");
    internal static byte[] SizeBytes(long size)=>
        Encoding.ASCII.GetBytes(size.ToString(Culture).PadLeft(SizeWidth));

    internal ClearAttachmentFrame(PdfUnencryptedAttachment info)
    {
        Info=info;
        key=PdfFile.TextBytes(info.FileName);
        using var buffer=new MemoryStream();
        var writer=new PdfFile.ValueWriter(buffer);
        writer.Ascii("%PDF-"+info.Version+"\n%");
        buffer.Write([0xd3,0xeb,0xe9,0xe1,10]);
        offsets[FileSpec]=buffer.Length;
        writer.Ascii(Header(FileSpec));
        ObjectPlan.WriteObject(buffer,new Dict
        {
            ["Type"]="Filespec",
            ["F"]=PortableName(info.FileName),["Desc"]=PdfFile.TextBytes("Attached file ("+info.MediaType+")"),
            ["UF"]=key,["EF"]=new Dict { ["F"]=Ref(Embedded),["UF"]=Ref(Embedded) }
        });
        offsets[Length]=buffer.Length;
        writer.Ascii(Header(Length));
        SizePosition=checked((int)buffer.Length);
        // Right-align in white space so a forward-only source needs a single pass.
        buffer.Write(SizeBytes(info.Length));
        writer.Ascii("\nendobj\n");
        offsets[Embedded]=buffer.Length;
        writer.Ascii(Header(Embedded));
        writer.Write(new Dict
        {
            ["Type"]="EmbeddedFile",["Subtype"]=info.MediaType,["Length"]=Ref(Length),
            ["Params"]=new Dict
            {
                ["Size"]=Ref(Length),["ModDate"]=PdfFile.TextBytes(info.Modified.UtcDateTime.ToString(Stamp,Culture))
            }
        });
        writer.Ascii("\nstream\n");
        Prefix=buffer.ToArray();
        if (Prefix.Length>EdgeBudget) throw new InvalidDataException("Attachment header size limit.");
    }

    internal byte[] Suffix(long length,byte[] id,out int indexPosition)
    {
        using var buffer=new MemoryStream();
        var writer=new PdfFile.ValueWriter(buffer);
        long origin=checked(Prefix.LongLength+length);
        void Object(int number,Dict item)
        {
            offsets[number]=checked(origin+buffer.Length);
            writer.Ascii(Header(number));
            ObjectPlan.WriteObject(buffer,item);
        }

        writer.Ascii("\nendstream\nendobj\n");
        Object(Root,new Dict
        {
            ["Type"]="Catalog",["Pages"]=Ref(Pages),["Lang"]=PdfFile.TextBytes("en"),
            ["PageMode"]="UseAttachments",
            ["Names"]=new Dict { ["EmbeddedFiles"]=new Dict { ["Names"]=new object[] { key,Ref(FileSpec) } } }
        });
        Object(Pages,new Dict
        {
            ["Type"]="Pages",["Kids"]=new object[] { Ref(Page) },["Count"]=1
        });
        Object(Page,new Dict
        {
            ["Type"]="Page",["Parent"]=Ref(Pages),["MediaBox"]=new object[] { 0,0,432,288 },
            ["Resources"]=new Dict(),["Contents"]=Ref(Contents)
        });
        Object(Contents,new Dict { Stream=Cover });
        indexPosition=checked((int)buffer.Length);
        offsets[Index]=checked(origin+indexPosition);
        // 7.5.8 and Annex C. Retain all eight address bytes, including
        // for the objects that occur after the large attachment.
        var directory=new byte[offsets.Length*11];
        BinaryPrimitives.WriteUInt16BigEndian(directory.AsSpan(9),65535);
        for (int i=1;i<offsets.Length;i++)
        {
            directory[i*11]=1;
            BinaryPrimitives.WriteInt64BigEndian(directory.AsSpan(i*11+1),offsets[i]);
        }
        Object(Index,new Dict
        {
            ["Type"]="XRef",["Size"]=offsets.Length,["Root"]=Ref(Root),["W"]=new object[] { 1,8,2 },
            ["ID"]=new object[] { id,id },Stream=directory
        });
        writer.Ascii("\nstartxref\n"+offsets[Index].ToString(Culture)+"\n%%EOF\n");
        if (buffer.Length>EdgeBudget) throw new InvalidDataException("Attachment trailer size limit.");
        return buffer.ToArray();
    }

    static InvalidDataException OtherLayout()=>
        new("Expected an unmodified single-file unencrypted attachment PDF.");

    // Reuse the PDF lexer only to obtain variable fields. Compare every
    // non-payload byte to the regenerated framing before exporting anything.
    // No directory search or repair can expose a prior revision, filtered
    // data, external file, alternate attachment or encrypted document.
    internal static ClearAttachmentFrame Verify(Stream source,long start,CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        long available=source.Length-start;
        if (available<=0) throw OtherLayout();
        var input=new byte[(int)Math.Min(available,EdgeBudget)];
        source.ReadExactly(input);
        string version=input.AsSpan().StartsWith("%PDF-1.7\n"u8) ? "1.7" : "2.0";
        var lex=new Lexer(input);
        if (!lex.Take("1 0 obj"u8) || lex.Read() is not Dict spec ||
            spec.Get("UF") is not byte[] key || !lex.Take("endobj"u8) || !lex.Take("2 0 obj"u8) ||
            input.Length-lex.Position<SizeWidth+1 ||
            !long.TryParse(input.AsSpan(lex.Position+1,SizeWidth),NumberStyles.AllowLeadingWhite,Culture,out long size) ||
            size<0 || size>=available) throw OtherLayout();
        lex.Position+=SizeWidth+1;
        if (!lex.Take("endobj"u8) || !lex.Take("3 0 obj"u8) || lex.Read() is not Dict file ||
            file.Get("Subtype") is not string media || !ValidMedia(media) ||
            file.Get("Params") is not Dict parameters || parameters.Get("ModDate") is not byte[] raw ||
            !DateTimeOffset.TryParseExact(Encoding.ASCII.GetString(raw),Stamp,Culture,
                DateTimeStyles.AssumeUniversal|DateTimeStyles.AdjustToUniversal,out var modified))
            throw OtherLayout();
        string name=key is [254,255,..] ? Encoding.BigEndianUnicode.GetString(key,2,key.Length-2) :
            Encoding.ASCII.GetString(key);
        if (!ValidName(name)) throw OtherLayout();
        var frame=new ClearAttachmentFrame(new(name,media,modified,size,version));
        if (!input.AsSpan().StartsWith(frame.Prefix)) throw OtherLayout();
        token.ThrowIfCancellationRequested();

        long remainder=available-size-frame.Prefix.Length;
        if (remainder is <=0 or >EdgeBudget) throw OtherLayout();
        var end=new byte[(int)remainder];
        source.Position=source.Length-remainder;
        source.ReadExactly(end);
        var pattern=frame.Suffix(size,new byte[16],out int indexPosition);
        if (pattern.Length!=end.Length) throw OtherLayout();
        var index=new Lexer(end,indexPosition);
        if (!index.Take("8 0 obj"u8) || index.Read() is not Dict directory ||
            directory.Get("ID") is not object?[] pair || pair is not [byte[] { Length:16 } id,_] ||
            !end.AsSpan().SequenceEqual(frame.Suffix(size,id,out _))) throw OtherLayout();
        token.ThrowIfCancellationRequested();
        return frame;
    }

    // Fixed vector cover keeps the framing independent of installed fonts.
    // The label outlines read ATTACHMENT. ActualText supplies the instruction.
    static readonly byte[] Cover="""
        q
        0.965 0.976 0.98 rg 0 0 432 288 re f
        /Span << /ActualText (Open the attachments pane to access the file.) >> BDC
        0.035 0.41 0.43 RG 7 w 1 J 1 j
        224 188 m 224 147 l 224 136 207 136 207 147 c
        207 196 l 207 221 244 221 244 196 c
        244 145 l 244 106 188 106 188 145 c 188 188 l S
        0.06 0.18 0.26 RG 2 w
        132 64 m 138 80 l 144 64 l 135 70 m 141 70 l
        149 80 m 161 80 l 155 80 m 155 64 l
        166 80 m 178 80 l 172 80 m 172 64 l
        183 64 m 189 80 l 195 64 l 186 70 m 192 70 l
        212 78 m 196 88 196 56 212 66 c
        218 80 m 218 64 l 230 80 m 230 64 l 218 72 m 230 72 l
        237 64 m 237 80 l 243 71 l 249 80 l 249 64 l
        266 80 m 256 80 l 256 64 l 266 64 l 256 72 m 264 72 l
        273 64 m 273 80 l 285 64 l 285 80 l
        291 80 m 303 80 l 297 80 m 297 64 l S
        EMC
        Q
        """u8.ToArray();
}
