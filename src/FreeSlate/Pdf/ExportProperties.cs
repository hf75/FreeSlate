using System.Text;
using System.Xml;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // Use only properties selected by the caller for the new copy.
    // The backend dates the supplied clock time with the host's local
    // offset, even for UTC values. Keep all instants under our control.
    internal static byte[] VisualProperties(bool modern, string? title, string? subject, string? author,
        string? keywords, string? creator, string? producer, DateTime? creation, DateTime? modified)
    {
        int budget = PacketLimit;
        string? Check(string? value)
        {
            if (string.IsNullOrEmpty(value)) return null;
            if ((budget -= value.Length) < 0) throw new InvalidDataException("PDF metadata size limit.");
            try { return XmlConvert.VerifyXmlChars(value); }
            catch (XmlException ex) { throw new ArgumentException("Invalid document property.",ex); }
        }
        title = Check(title);
        subject = Check(subject);
        author = Check(author);
        keywords = Check(keywords);
        creator = Check(creator);
        producer = Check(producer) ?? "FreeSlate";

        static DateTime Utc(DateTime time) => time.Kind == DateTimeKind.Local
            ? time.ToUniversalTime() : DateTime.SpecifyKind(time,DateTimeKind.Utc);
        if (modern)
        {
            var packet = new XmpUpdate(null);
            packet.Simple(DublinCore,"format","application/pdf");
            packet.Simple(XmpPdf,"PDFVersion","2.0");
            packet.Simple(XmpPdf,"Producer",producer);
            packet.Simple(XmpBasic,"CreatorTool",creator);
            packet.Simple(XmpPdf,"Keywords",keywords);
            if (title != null) packet.Localized("title",new Dictionary<string,string> { ["x-default"] = title });
            if (subject != null) packet.Localized("description",new Dictionary<string,string> { ["x-default"] = subject });
            if (author != null) packet.Authors([author]);
            if (creation.HasValue) packet.Simple(XmpBasic,"CreateDate",XmpStamp(Utc(creation.Value)));
            if (modified.HasValue) packet.Simple(XmpBasic,"ModifyDate",XmpStamp(Utc(modified.Value)));
            return packet.Serialize();
        }

        using var buffer = new MemoryStream();
        var writer = new PdfFile.ValueWriter(buffer);
        writer.Ascii("<<");
        void Field(string name,string? value)
        {
            if (value == null) return;
            writer.Ascii("\n/"+name+" ");
            if (value.All(c => c is >= ' ' and <= '~' and not ('(' or ')' or '\\')))
                writer.Ascii("("+value+")");
            else
                writer.Write(PdfFile.TextBytes(value));
        }
        Field("Title",title);
        Field("Author",author);
        Field("Subject",subject);
        Field("Keywords",keywords);
        Field("Creator",creator);
        Field("Producer",producer);
        if (creation.HasValue) Field("CreationDate",Encoding.ASCII.GetString(InfoStamp(Utc(creation.Value))));
        if (modified.HasValue) Field("ModDate",Encoding.ASCII.GetString(InfoStamp(Utc(modified.Value))));
        writer.Ascii("\n>>");
        return buffer.ToArray();
    }
}
