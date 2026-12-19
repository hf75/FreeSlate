using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Local XML syntax inspection. Counts include no values, names or script text.
/// A custom packet is preserved as opaque XML. Grammar coverage does not imply
/// that a particular host can run the form or reproduce its dynamic layout.</summary>
public sealed record PdfXfaInspection(int Packets, int GrammarElements, int GrammarAttributes,
    int DataElements, int CustomPackets, int InactiveScripts, int ExternalReferences);

public sealed partial class PdfDocument
{
    // The tolerant reader can project isolated legacy datasets. Before
    // rewriting a package or offering any program, require an unambiguous
    // XDP envelope, including real stream boundaries. Custom packets are
    // carried through without interpreting their data.
    void RequireXdp(CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        var raw = file.Resolve(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("XFA"));
        if (xfaDocument?.Root == null || XfaPackets.Count == 0 ||
            raw is object?[] items && (items.Length != 2 * XfaPackets.Count ||
                items.Where((item, index) => index % 2 == 1).Any(item => item is not Reference)))
            throw new InvalidDataException("Missing or incomplete XDP package.");
        new XfaCheck(this, new PdfDiagnostics(), token, packageOnly: true).Envelope(raw);
    }

    void CheckXfaPackets(PdfDiagnostics output, CancellationToken token)
    {
        var old = output.ObjectNumber;
        try
        {
            var form = file.Dictionary(file.Catalog.Get("AcroForm"));
            var raw = file.Resolve(form?.Get("XFA"));
            output.ObjectNumber = (raw as Dict)?.Number ?? form?.Number ?? file.Catalog.Number;
            var inspection = new XfaCheck(this, output, token);
            try { inspection.Envelope(raw); }
            finally { output.Xfa = inspection.Statistics(); }
        }
        finally { output.ObjectNumber = old; }
    }

    sealed partial class XfaCheck(PdfDocument doc, PdfDiagnostics output, CancellationToken token,
        bool packageOnly = false)
    {
        const string Xdp = "http://ns.adobe.com/xdp/";
        const string XfaBase = "http://www.xfa.org/schema/";
        const string XfaData = XfaBase + "xfa-data/1.0/";
        const int XmlBytes = 16 * 1024 * 1024;
        readonly string clause = doc.Version == "2.0" ? "K.2" : "12.7.8";
        int packets, elements, attributes, dataNodes, custom, scripts, external;
        int budget = 1_000_000;
        public PdfXfaInspection Statistics() => new(packets,elements,attributes,dataNodes,custom,scripts,external);

        void Issue(string code,string message,bool incomplete = false)
        {
            if (packageOnly) throw new InvalidDataException("Invalid XDP package. " + message);
            output.Add(clause,"xfa."+code,message,incomplete ? "Limitation" : "Error");
        }

        void Step()
        {
            token.ThrowIfCancellationRequested();
            if (--budget < 0) throw new InvalidDataException("PDF XFA schema work limit.");
        }

        public void Envelope(object? raw)
        {
            if (doc.XfaPackets.Count == 0) return; // Envelope or decoding error already reported.
            int? owner = output.ObjectNumber;
            var items = raw as object?[];
            if (items != null && (items.Length < 4 ||
                doc.XfaPackets[0].Name is not ("xdp:xdp" or "preamble") ||
                doc.XfaPackets[^1].Name is not ("/xdp:xdp" or "postamble")))
            {
                Issue("wrappers","A packet array requires opening and closing XDP packets.");
                return;
            }
            if (doc.packetData.Sum(x => (long)x.Length) > XmlBytes)
            {
                Issue("xmlLimit","The local XFA resource exceeds the XML inspection limit.",true);
                return;
            }
            // ReadDataset keeps the original unmodified document, even in the
            // absence of template fields. Its XML reader prohibits DTDs.
            _ = doc.Dataset;
            if (doc.xfaDocument?.Root is not { } root) return;
            if (root.Name != XName.Get("xdp", Xdp))
            {
                Issue("xdp","The document root must be xdp in the XDP namespace.");
                return;
            }
            if (root.Nodes().OfType<XText>().Any(t => !string.IsNullOrWhiteSpace(t.Value)))
                Issue("xdpText","XDP must contain packet elements without intervening character data.");
            if (root.Attribute("timeStamp") is { } time &&
                !DateTimeOffset.TryParseExact(time.Value,
                    ["yyyy-MM-dd'T'HH:mm:sszzz","yyyy-MM-dd'T'HH:mm:ss'Z'","yyyy-MM-dd'T'HH:mm:ss.FFFFFFFzzz","yyyy-MM-dd'T'HH:mm:ss.FFFFFFF'Z'"],
                    CultureInfo.InvariantCulture,DateTimeStyles.AssumeUniversal,out _))
                Issue("timestamp","An XDP time stamp requires an ISO date, time and time zone.");
            if (items != null) Boundaries(items);
            var known = new HashSet<string>(StringComparer.Ordinal);
            var identifiers = new HashSet<string>(StringComparer.Ordinal);
            foreach (var packet in root.Elements())
            {
                Step();
                if (items != null && (packets+1)*2+1 < items.Length)
                    output.ObjectNumber = doc.file.Dictionary(items[(packets+1)*2+1])?.Number ?? owner;
                packets++;
                string name = packet.Name.LocalName, uri = packet.Name.NamespaceName;
                if (!PacketNamespace(name,uri,out var expected))
                {
                    if (expected != null)
                        Issue("packetNamespace","A standard XFA packet uses an incorrect namespace.");
                    else
                    {
                        custom++;
                        if (!packageOnly) Issue("custom","A private XDP packet has no applicable local schema.",true);
                    }
                    continue;
                }
                if (name is not ("stylesheet" or "Signature") && !known.Add(name))
                    Issue("duplicate","An XDP singleton packet occurs more than once.");
                if (packageOnly)
                {
                    if (name == "datasets")
                    {
                        var roots = packet.Elements().Where(e => e.Name.LocalName == "data").Take(2).ToArray();
                        if (roots.Length > 1 || roots.Length == 1 && roots[0].Name.NamespaceName != XfaData)
                            Issue("dataPacket","Ambiguous XFA data root or namespace.");
                    }
                    continue;
                }
                if (name == "datasets") CheckData(packet);
                else if (name is "template" or "config" or "localeSet" or "sourceSet" or "connectionSet")
                    CheckGrammar(name,packet,identifiers);
                else CheckOther(name,packet);
            }
            output.ObjectNumber = owner;
        }

        // Test the XML tree *and* actual byte boundaries. At each stream
        // change a private processing instruction must be a direct child
        // of xdp. This also handles inherited namespace declarations,
        // comments, CDATA, embedded angle brackets and split end tags.
        void Boundaries(object?[] items)
        {
            string key = "pdf-packet-" + Guid.NewGuid().ToString("N");
            var encoding = PacketEncoding(doc.packetData[0]);
            var mark = encoding.GetBytes("<?"+key+"?>");
            using var joined = new MemoryStream();
            for (int i=0; i<doc.packetData.Count; i++)
            {
                Step();
                if (i != 0) joined.Write(mark);
                joined.Write(doc.packetData[i]);
            }
            joined.Position = 0;
            var settings = new XmlReaderSettings
            {
                DtdProcessing=DtdProcessing.Prohibit, XmlResolver=null,
                MaxCharactersInDocument=XmlBytes+1_000_000
            };
            var owner = output.ObjectNumber;
            try
            {
                using var reader = XmlReader.Create(joined,settings);
                int i=0, count=0;
                bool invalid=false;
                while (reader.Read())
                {
                    Step();
                    if (reader.Depth>64) throw new InvalidDataException("XFA XML nesting limit.");
                    if (reader.NodeType==XmlNodeType.ProcessingInstruction && reader.Name==key)
                    {
                        if (reader.Depth!=1 || count!=(i==0 ? 0 : 1)) invalid=true;
                        i++;
                        count=0;
                    }
                    else if (reader.NodeType==XmlNodeType.Element && reader.Depth==1)
                    {
                        count++;
                        if (i<=0 || i>=doc.XfaPackets.Count-1) { invalid=true; continue; }
                        string name=doc.XfaPackets[i].Name;
                        if (name!=reader.Name && name!=reader.LocalName)
                        {
                            output.ObjectNumber=doc.file.Dictionary(items[2*i+1])?.Number ?? owner;
                            Issue("packetName","The packet name does not identify its XML element.");
                            output.ObjectNumber=owner;
                        }
                    }
                }
                if (i!=doc.XfaPackets.Count-1 || count!=0 || invalid)
                    Issue("packetBoundary","Each intermediate stream must hold a single complete XDP packet.");
            }
            catch (XmlException)
            {
                Issue("packetBoundary","An XFA packet boundary interrupts XML syntax.");
            }
            finally { output.ObjectNumber=owner; }
        }

        internal static Encoding PacketEncoding(ReadOnlySpan<byte> prefix)
        {
            if (prefix is [0,0,254,255,..] or [0,0,0,60,..]) return new UTF32Encoding(true,true);
            if (prefix is [255,254,0,0,..] or [60,0,0,0,..]) return Encoding.UTF32;
            if (prefix is [254,255,..] or [0,60,..]) return Encoding.BigEndianUnicode;
            if (prefix is [255,254,..] or [60,0,..]) return Encoding.Unicode;
            return Encoding.UTF8;
        }

        bool PacketNamespace(string name,string uri,out string? expected)
        {
            expected = name switch
            {
                "template" => XfaBase+"xfa-template/",
                "form" => XfaBase+"xfa-form/",
                "config" => XfaBase+"xci/",
                "sourceSet" => XfaBase+"xfa-source-set/",
                "connectionSet" => XfaBase+"xfa-connection-set/",
                "localeSet" => XfaBase+"xfa-locale-set/",
                "xdc" => XfaBase+"xdc/",
                "datasets" => XfaData,
                "stylesheet" => "http://www.w3.org/1999/XSL/Transform",
                "pdf" => Xdp+"pdf/",
                "xfdf" => "http://ns.adobe.com/xfdf/",
                "xmpmeta" => "http://ns.adobe.com/xmpmeta/",
                "Signature" => SignatureNs,
                _ => null
            };
            if (expected==null) return false;
            if (name=="xmpmeta" && uri=="adobe:ns:meta/") return true;
            if (name is "template" or "form" or "config" or "sourceSet" or "connectionSet" or "localeSet" or "xdc")
            {
                if (!uri.StartsWith(expected,StringComparison.Ordinal) || !uri.EndsWith('/')) return false;
                string v=uri[expected.Length..].TrimEnd('/');
                if (!System.Version.TryParse(v,out var version) || version.Build!=-1 || version.Major==0 ||
                    uri!=expected+version+"/") return false;
                if (version>new System.Version(3,3))
                    Issue("newVersion","An XFA namespace is newer than the checked vocabulary.",true);
                return true;
            }
            return uri==expected;
        }

        const string SignatureNs="http://www.w3.org/2000/09/xmldsig#";

        void InactiveResource()
        {
            external++;
            Issue("external","An external XML resource is outside local verification.",true);
        }

        void CheckOther(string kind,XElement packet)
        {
            switch (kind)
            {
                case "stylesheet":
                    if (packet.Attribute("version")==null)
                        Issue("stylesheet","An XSLT stylesheet requires a version.");
                    Issue("inactiveTransform","The embedded transformation was not executed.",true);
                    break;
                case "pdf":
                    if (packet.Attribute("href") != null) InactiveResource();
                    if (packet.HasElements || packet.Attribute("href")==null)
                    {
                        XNamespace ns = packet.Name.Namespace;
                        if (packet.Elements().Take(2).ToArray() is not [var file] || file.Name!=ns+"document" ||
                            file.Elements().Take(2).ToArray() is not [var chunk] || chunk.Name!=ns+"chunk" ||
                            chunk.HasElements || !Base64(chunk.Value,pdf:true))
                            Issue("pdfChunk","A local PDF packet requires one document and one base64 PDF chunk.");
                        else Issue("embeddedPdf","The nested PDF payload was not opened.",true);
                    }
                    break;
                case "Signature":
                    XmlSignature(packet);
                    break;
                default:
                    Issue("hostPacket","A supplemental XDP packet has no applicable local execution model.",true);
                    break;
            }
        }

        void XmlSignature(XElement signature)
        {
            XNamespace ns=SignatureNs;
            if (signature.Elements(ns+"SignedInfo").Count()!=1 || signature.Elements(ns+"SignatureValue").Count()!=1)
                Issue("xmlSignature","An XML signature requires SignedInfo and SignatureValue.");
            Issue("xmlTrust","XML signature transforms and trust were not evaluated.",true);
        }

        static bool Base64(string value,bool pdf=false)
        {
            var data = new byte[value.Length/4*3+3];
            return Convert.TryFromBase64String(value,data,out int n) &&
                (!pdf || data.AsSpan(0,n).StartsWith("%PDF-"u8));
        }
    }
}
