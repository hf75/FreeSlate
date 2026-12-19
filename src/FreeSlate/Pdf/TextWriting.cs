using System.Collections.Frozen;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Encodings of a human-readable text value. Automatic uses plain ASCII when
/// possible and UTF-16BE otherwise. UTF-8 is available in PDF 2.0.</summary>
public enum PdfTextEncoding { Automatic, PdfDocEncoding, Utf16BigEndian, Utf8 }

/// <summary>Produces the decoded bytes of a text string or text stream (7.9.2 and 7.9.3).
/// The caller supplies any delimiters, escaping, filters or encryption.</summary>
public static class PdfTextString
{
    static readonly UnicodeEncoding Utf16 = new(true,false,true);
    static readonly UTF8Encoding Utf8 = new(false,true);

    // Invert the same repertoire that the reader uses. Unassigned slots
    // are never used as aliases for the corresponding Latin-1 characters.
    static readonly FrozenDictionary<char,byte> DocBytes = BuildTable();
    static FrozenDictionary<char,byte> BuildTable()
    {
        byte[] codes=Enumerable.Range(0,256).Select(i=>(byte)i).Where(b=>!PdfFile.UndefinedPdfDocByte(b)).ToArray();
        return PdfFile.DecodePdfDoc(codes).Zip(codes).ToFrozenDictionary(p=>p.First,p=>p.Second);
    }

    /// <summary>Language runs use offsets in the original UTF-16 string. A prefix can
    /// retain the enclosing language. The explicit runs then cover the rest without gaps.
    /// Use a two-letter language with an optional two-letter country, such as de-AT.</summary>
    public static byte[] Encode(string text, PdfTextEncoding encoding=PdfTextEncoding.Automatic,
        string version="2.0", IReadOnlyList<PdfTextLanguageRange>? languages=null) =>
        EncodeCore(text,encoding,version,languages,false);

    internal static byte[] EncodeCore(string text,PdfTextEncoding encoding,string version,
        IReadOnlyList<PdfTextLanguageRange>? languages,bool note)
    {
        ArgumentNullException.ThrowIfNull(text);
        if (!PdfFile.IsVersion(version))
            throw new ArgumentOutOfRangeException(nameof(version));
        if (encoding is < PdfTextEncoding.Automatic or > PdfTextEncoding.Utf8 ||
            encoding==PdfTextEncoding.Utf8 && version!="2.0")
            throw new ArgumentException("Unsupported PDF text encoding for this version.",nameof(encoding));
        if (text.Length>4_194_304 || text.AsSpan().IndexOfAny('\0','\x1b')>=0)
            throw new InvalidDataException("PDF text string limit or reserved character.");
        int count=languages?.Count ?? 0;
        if (count is < 0 or > 65_536) throw new InvalidDataException("PDF language range limit.");
        if (count==0)
        {
            if (note) text=text.ReplaceLineEndings("\r");
            if (encoding==PdfTextEncoding.Automatic && text.All(c=>c is >= ' ' and <= '~' or '\r' or '\n' or '\t'))
                return Encoding.ASCII.GetBytes(text);
            if (encoding==PdfTextEncoding.PdfDocEncoding)
            {
                var bytes=new byte[text.Length];
                for (int i=0;i<text.Length;i++)
                    if (!DocBytes.TryGetValue(text[i],out bytes[i]))
                        throw new ArgumentException("Cannot represent this text in PDFDocEncoding.",nameof(text));
                if (bytes is [254,255,..] || version=="2.0" && bytes is [239,187,191,..])
                    throw new ArgumentException("PDFDocEncoding text conflicts with a Unicode signature.",nameof(text));
                return bytes;
            }
            return encoding==PdfTextEncoding.Utf8
                ? [0xef,0xbb,0xbf,..Utf8.GetBytes(text)]
                : [0xfe,0xff,..Utf16.GetBytes(text)];
        }
        if (encoding==PdfTextEncoding.PdfDocEncoding)
            throw new ArgumentException("Language ranges require Unicode.",nameof(languages));
        bool be=encoding!=PdfTextEncoding.Utf8;
        Encoding unicode=be ? Utf16 : Utf8;
        using var buffer=new MemoryStream();
        if (be) buffer.Write([0xfe,0xff]);
        else buffer.Write([0xef,0xbb,0xbf]);
        void Escape()
        {
            if (be) buffer.WriteByte(0);
            buffer.WriteByte(27);
        }
        void Append(int from,int end)
        {
            if (end==from) return;
            if (note && end<text.Length && text[end-1]=='\r' && text[end]=='\n')
                throw new ArgumentException("A language boundary splits a line break.",nameof(languages));
            string part=text[from..end];
            buffer.Write(unicode.GetBytes(note ? part.ReplaceLineEndings("\r") : part));
        }
        int next=0;
        for (int i=0;i<count;i++)
        {
            var run=languages![i];
            if (run==null || run.Start<0 || run.Length<=0 || run.Start>text.Length-run.Length ||
                i!=0 && run.Start!=next || !PdfLanguage.EscapeTag(run.Language))
                throw new ArgumentException("Invalid language range, language or country.",nameof(languages));
            if (i==0) Append(0,run.Start);
            Escape();
            string tag=run.Language;
            buffer.WriteByte((byte)char.ToLowerInvariant(tag[0]));
            buffer.WriteByte((byte)char.ToLowerInvariant(tag[1]));
            if (tag.Length==5)
            {
                buffer.WriteByte((byte)char.ToUpperInvariant(tag[3]));
                buffer.WriteByte((byte)char.ToUpperInvariant(tag[4]));
            }
            Escape();
            next=run.Start+run.Length;
            Append(run.Start,next);
        }
        if (next!=text.Length)
            throw new ArgumentException("Language ranges must cover the suffix of the text.",nameof(languages));
        return buffer.ToArray();
    }
}
