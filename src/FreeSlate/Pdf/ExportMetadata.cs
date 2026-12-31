using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 9.10.3. The fonts of the graphics backend say for every letter they are
    // used with what it means, or nought where nobody knows. "usual" is whether
    // none of them stands in the private area, whose letters mean something to
    // their font alone.
    bool Readable(out bool usual)
    {
        usual = true;
        foreach (int id in index.Keys)
        {
            if (Dictionary(new Reference(id,index[id].Generation)) is not { } font || font.Get("Type") is not "Font" || font.Get("Subtype") is "CIDFontType0" or "CIDFontType2") continue;
            if (Dictionary(font.Get("ToUnicode")) is not { Stream:not null } map) return false;
            string text = Encoding.ASCII.GetString(Decode(map));
            for (int at = text.IndexOf("beginbf",StringComparison.Ordinal); at >= 0 && (at = text.IndexOf("> <",at,StringComparison.Ordinal)) >= 0; at++)
            {
                // The last of the two or three in a line.
                int end = text.IndexOf('\n',at), last = text.LastIndexOf('<',end < 0 ? text.Length-1 : end)+1;
                if (last < at || last+4 > text.Length || !ushort.TryParse(text.AsSpan(last,4),System.Globalization.NumberStyles.AllowHexSpecifier,null,out var letter)) return false;
                if (letter is 0 or 0xFEFF or 0xFFFE) return false;
                if (letter is >= 0xE000 and <= 0xF8FF or >= 0xDB80 and <= 0xDBFF) usual = false;
                at = Math.Max(at,last);
            }
        }
        return true;
    }

    static readonly XNamespace Rdf = "http://www.w3.org/1999/02/22-rdf-syntax-ns#", Dc = "http://purl.org/dc/elements/1.1/",
        XmpBasic = "http://ns.adobe.com/xap/1.0/", XmpPdf = "http://ns.adobe.com/pdf/1.3/", XmpArchive = "http://www.aiim.org/pdfa/ns/id/",
        XmpAccess = "http://www.aiim.org/pdfua/ns/id/";

    // 14.3.2 and ISO 14289-1, 5. The metadata of a new file that says that
    // everybody can read it: what its information dictionary says, or for an
    // archive the packet it has, in which PDF/A wants the property described.
    Dict AccessibleMetadata(Dict? packet,bool everybody,bool usual)
    {
        XElement tree;
        if (packet?.Stream != null)
        {
            tree = XElement.Parse(Encoding.UTF8.GetString(Decode(packet)).Split("<?xpacket")[1].Split("?>",2)[1]);
            var all = tree.Element(Rdf+"RDF") ?? throw new InvalidDataException("Unexpected PDF export metadata.");
            // ISO 19005-2, 6.8. A structure and letters that all mean something make level A of it.
            if (usual && all.Descendants(XmpArchive+"conformance").FirstOrDefault() is { } level) level.Value = "A";
            if (!everybody) return Packet();
            XNamespace extension = "http://www.aiim.org/pdfa/ns/extension/", schema = "http://www.aiim.org/pdfa/ns/schema#", property = "http://www.aiim.org/pdfa/ns/property#";
            var resource = new XAttribute(Rdf+"parseType","Resource");
            all.Add(Accessible(),new XElement(Rdf+"Description",new XAttribute(Rdf+"about",""),
                new XAttribute(XNamespace.Xmlns+"pdfaExtension",extension),new XAttribute(XNamespace.Xmlns+"pdfaSchema",schema),new XAttribute(XNamespace.Xmlns+"pdfaProperty",property),
                new XElement(extension+"schemas",new XElement(Rdf+"Bag",new XElement(Rdf+"li",resource,
                    new XElement(schema+"schema","PDF/UA identification"),new XElement(schema+"namespaceURI",XmpAccess.NamespaceName),new XElement(schema+"prefix","pdfuaid"),
                    new XElement(schema+"property",new XElement(Rdf+"Seq",new XElement(Rdf+"li",resource,
                        new XElement(property+"name","part"),new XElement(property+"valueType","Integer"),new XElement(property+"category","internal"),
                        new XElement(property+"description","The part of ISO 14289 the file conforms to")))))))));
        }
        else
        {
            var info = Dictionary(trailer.Get("Info"));
            string? Said(string key) => Text(info?.Get(key)) is { Length:>0 } text ? text : null;
            XElement? List(XName name,string kind,string? text) => text == null ? null
                : new(name,new XElement(Rdf+kind,new XElement(Rdf+"li",kind == "Alt" ? new XAttribute(XNamespace.Xml+"lang","x-default") : null,text)));
            XElement? Plain(XName name,string? text) => text == null ? null : new(name,text);
            XNamespace meta = "adobe:ns:meta/";
            tree = new(meta+"xmpmeta",new XAttribute(XNamespace.Xmlns+"x",meta),new XElement(Rdf+"RDF",new XAttribute(XNamespace.Xmlns+"rdf",Rdf),
                new XElement(Rdf+"Description",new XAttribute(Rdf+"about",""),new XAttribute(XNamespace.Xmlns+"dc",Dc),new XAttribute(XNamespace.Xmlns+"xmp",XmpBasic),
                    new XAttribute(XNamespace.Xmlns+"pdf",XmpPdf),
                    new XElement(Dc+"format","application/pdf"),List(Dc+"title","Alt",Said("Title")),List(Dc+"creator","Seq",Said("Author")),List(Dc+"description","Alt",Said("Subject")),
                    Plain(XmpPdf+"Keywords",Said("Keywords")),Plain(XmpPdf+"Producer",Said("Producer")),Plain(XmpBasic+"CreatorTool",Said("Creator")),
                    Plain(XmpBasic+"CreateDate",Moment(Said("CreationDate"))),Plain(XmpBasic+"ModifyDate",Moment(Said("ModDate")))),
                Accessible()));
        }
        return Packet();

        Dict Packet() => new() { ["Type"] = "Metadata", ["Subtype"] = "XML",
            Stream = Encoding.UTF8.GetBytes("<?xpacket begin=\"\uFEFF\" id=\"W5M0MpCehiHzreSzNTczkc9d\"?>\n"+tree+"\n<?xpacket end=\"w\"?>\n") };

        static XElement Accessible() => new(Rdf+"Description",new XAttribute(Rdf+"about",""),new XAttribute(XNamespace.Xmlns+"pdfuaid",XmpAccess),new XElement(XmpAccess+"part","1"));

        // 7.9.4. The date as the backend writes it, with a zone, in the form of ISO 8601.
        static string? Moment(string? date)
        {
            if (date is not { Length:>=16 } || !date.StartsWith("D:",StringComparison.Ordinal)) return null;
            string zone = date[16..].Replace("'","");
            return $"{date[2..6]}-{date[6..8]}-{date[8..10]}T{date[10..12]}:{date[12..14]}:{date[14..16]}{(zone.Length == 5 ? zone[..3]+":"+zone[3..] : "Z")}";
        }
    }
}
