using System.Xml.Linq;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // An XMP packet may be supplied without scanning instructions. When
    // present, a header and trailer bracket the XML. Never interpret any
    // additional processing instruction as an external resource request.
    const string PacketId = "W5M0MpCehiHzreSzNTczkc9d";
    static bool PacketWrapper(XDocument document, bool rewrite)
    {
        var markers = document.DescendantNodes().OfType<XProcessingInstruction>()
            .Where(i => i.Target == "xpacket").Take(3).ToArray();
        if (markers.Length == 0) return true;
        if (markers.Length != 2 || markers.Any(i => i.Parent != null) ||
            !markers[0].IsBefore(document.Root!) || !document.Root!.IsBefore(markers[1])) return false;
        static List<(string Key, string Value, char Quote)> Attributes(string text)
        {
            var values = new List<(string, string, char)>();
            var names = new HashSet<string>();
            int i = 0;
            while (i < text.Length)
            {
                if (values.Count >= 128) return [];
                int end = text.IndexOf('=', i);
                if (end <= i || end + 1 >= text.Length || text[end + 1] is not ('\'' or '"')) return [];
                string name = text[i..end];
                if (name.Any(char.IsWhiteSpace) || !names.Add(name)) return [];
                char quote = text[end + 1];
                i = end + 2;
                end = text.IndexOf(quote, i);
                if (end < 0 || (end + 1 < text.Length && text[end + 1] != ' ')) return [];
                values.Add((name, text[i..end], quote));
                i = end + 2;
            }
            return values;
        }
        var header = Attributes(markers[0].Data);
        var trailer = Attributes(markers[1].Data);
        if (header.Count < 2 || header[0] is not ("begin", "" or "\uFEFF", _) ||
            header[1] is not ("id", PacketId, _) || trailer.Count == 0 ||
            trailer[0] is not ("end", "r" or "w", _)) return false;
        if (rewrite)
        {
            // The replacement is UTF-8. Drop deprecated length and encoding
            // hints tied to the previous byte representation.
            header[0] = ("begin", "\uFEFF", '"');
            markers[0].Data = string.Join(" ", header.Where(a => a.Key is not ("bytes" or "encoding"))
                .Select(a => $"{a.Key}={a.Quote}{a.Value}{a.Quote}"));
        }
        return true;
    }
}
