using System.Globalization;
using System.Text;
using FreeSlate;

namespace PdfScriptCheck;

static class Samples
{
    const string Appearance = "/Type /XObject /Subtype /Form /BBox [0 0 20 20] /Resources << >>";
    const string Annotation = "/Type /Annot /Rect [20 20 80 50] /AP << /N 5 0 R >> ";
    const string Widget = "/Subtype /Widget /FT /Btn /Ff 65536 /T (Run) ";
    const string Form = "/AcroForm << /Fields [4 0 R] >> ";

    static string Stream(string content, string entries = "") =>
        $"<< {entries} /Length {content.Length} >>\nstream\n{content}\nendstream";

    static string Spec(string name, int stream) =>
        $"<< /Type /Filespec /F ({name}) /UF ({name}) /EF << /F {stream} 0 R >> >>";

    internal static PdfDocument Document(bool modern) =>
        Open(modern, "/AcroForm << /Fields [4 0 R] /CO [4 0 R] >> " +
            "/Names << /JavaScript << /Names [(first) 6 0 R (second) 7 0 R] >> >> " +
            "/OpenAction << /S /JavaScript /JS (event.value = -1;) >>",
            "/Subtype /Widget /FT /Tx /T (code) /V (old) " +
            "/A << /S /JavaScript /JS (event.value = plus(3);) >> " +
            "/AA << /K << /S /JavaScript /JS (event.value = event.value.trim();) >> " +
            "/V << /S /JavaScript /JS (event.rc = event.value !== 'bad';) >> " +
            "/C << /S /JavaScript /JS (event.value += plus(0);) >> " +
            "/F << /S /JavaScript /JS (event.value = '[' + event.value + ']';) >> >>",
            "<< /S /JavaScript /JS (function plus(n) { return n + offset; }) >>",
            "<< /S /JavaScript /JS (var offset = 4; event.value = plus(1);) >>");

    internal static PdfDocument RichCommand(string name = "mark") =>
        Open(true, "", "/Subtype /RichMedia /RichMediaContent 6 0 R /RichMediaSettings " +
            "<< /Activation << /Configuration 7 0 R /Scripts [10 0 R] >> >> " +
            "/A << /S /RichMediaExecute /TA 4 0 R /TI 8 0 R " +
            $"/CMD << /Type /RichMediaCommand /C ({name}) /A [(test) 2 true] >> >>",
            "<< /Type /RichMediaContent /Configurations [7 0 R] /Assets << /Names [(a) 9 0 R (s) 10 0 R] >> >>",
            "<< /Subtype /3D /Instances [8 0 R] >>", "<< /Subtype /3D /Asset 9 0 R >>",
            Spec("asset", 11), Spec("first", 12), Stream("fixture", "/Type /EmbeddedFile /Subtype /model#2Fu3d"),
            Stream("var result = 'empty'; function mark(a,b,c){ result = [a,b,c].join('-'); } " +
                "function onSaveState() {return {text:result};}", "/Type /EmbeddedFile /Subtype /application#2Fjavascript"));

    internal static PdfDocument Action(string script, bool modern = true, string filter = "", string kind = "JavaScript") =>
        Open(modern, Form + "/OpenAction 6 0 R", Widget + "/A 6 0 R",
            $"<< /S /{kind} /JS 7 0 R >>", Stream(script, filter));

    internal static PdfDocument Slide(string script) =>
        Open(false, Form + "/Names << /AlternatePresentations << /Names [(Deck) 7 0 R] >> >>",
            Widget + "/A << /S /JavaScript /JS 6 0 R >>", Stream(script),
            "<< /Type /SlideShow /Subtype /Embedded /StartResource (root) /Resources << /Names [(root) 8 0 R] >> >>",
            Spec("slide", 9), Stream("local", "/Type /EmbeddedFile"));

    internal static PdfDocument Model(string script, bool modern = true, string filter = "") =>
        Open(modern, "", "/Subtype /3D /3DD 6 0 R /3DA << /AIS /L /DIS /U >>",
            Stream("fixture", "/Type /3D /Subtype /U3D /OnInstantiate 7 0 R"), Stream(script, filter));

    internal static PdfArtworkModel Decode(string format, ReadOnlyMemory<byte> data)
    {
        if (format != "U3D" || !data.Span.SequenceEqual("fixture"u8)) throw new InvalidDataException();
        return new PdfArtworkModel([new PdfArtworkPart("face", null, PdfMatrix3.Identity, [])]);
    }

    internal static PdfDocument Rich(string first, string second, string filter = "") =>
        Open(true, "", "/Subtype /RichMedia /RichMediaContent 6 0 R /RichMediaSettings " +
            "<< /Activation << /Configuration 7 0 R /Scripts [10 0 R 11 0 R] >> >>",
            "<< /Type /RichMediaContent /Configurations [7 0 R] " +
            "/Assets << /Names [(a) 9 0 R (s) 10 0 R (t) 11 0 R] >> >>",
            "<< /Subtype /Sound /Instances [8 0 R] >>",
            "<< /Subtype /Sound /Asset 9 0 R >>",
            Spec("asset", 12), Spec("first", 13), Spec("second", 14),
            Stream("opaque", "/Type /EmbeddedFile /Subtype /audio#2Fwav"),
            Stream(first, "/Type /EmbeddedFile /Subtype /text#2Fjavascript " + filter),
            Stream(second, "/Type /EmbeddedFile /Subtype /application#2Fjavascript"));

    internal static MemoryStream Xfa(bool modern = true, bool javascript = true)
    {
        const string packet = """
            <xdp:xdp xmlns:xdp="http://ns.adobe.com/xdp/">
              <template xmlns="http://www.xfa.org/schema/xfa-template/3.3/">
                <subform name="form" layout="tb">
                  <field name="skip" h="12pt"><value><text>hidden</text></value>
                    <event activity="initialize"><script contentType="application/x-javascript">this.presence = "hidden";</script></event>
                  </field>
                  <subform name="row" layout="tb">
                    <occur min="1" max="-1"/>
                    <breakBefore targetType="pageArea" startNew="1"><script contentType="application/x-javascript">this.instanceIndex === 1;</script></breakBefore>
                    <field name="name" h="16pt">
                      <calculate><script contentType="application/x-javascript">this.rawValue + "-calc";</script></calculate>
                      <validate scriptTest="error"><script contentType="application/x-javascript">this.rawValue.length > 4;</script></validate>
                      <event activity="initialize"><script contentType="application/x-javascript">this.rawValue += "!";</script></event>
                    </field>
                  </subform>
                </subform>
              </template>
              <xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/">
                <xfa:data><form><row><name>A</name></row><row><name>B</name></row></form></xfa:data>
              </xfa:datasets>
            </xdp:xdp>
            """;
        return Source(modern, "/NeedsRendering true /AcroForm << /Fields [] /XFA 6 0 R >>", "/Subtype /Text",
            Stream(javascript ? packet : packet.Replace(" contentType=\"application/x-javascript\"", "")));
    }

    static PdfDocument Open(bool modern, string catalog, string annotation, params string[] extra)
    {
        using var source = Source(modern, catalog, annotation, extra);
        return PdfDocument.Open(source);
    }

    static MemoryStream Source(bool modern, string catalog, string annotation, params string[] extra)
    {
        string[] objects =
        [
            $"<< /Type /Catalog /Pages 2 0 R {catalog} >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Resources << >> /Annots [4 0 R] >>",
            $"<< {Annotation}{annotation} >>", Stream("", Appearance), ..extra
        ];
        var source = new StringBuilder(modern ? "%PDF-2.0\n" : "%PDF-1.7\n");
        var offsets = new List<int>();
        for (int i = 0; i < objects.Length; i++)
        {
            offsets.Add(source.Length);
            source.Append(CultureInfo.InvariantCulture, $"{i + 1} 0 obj\n{objects[i]}\nendobj\n");
        }
        int xref = source.Length;
        source.Append(CultureInfo.InvariantCulture, $"xref\n0 {objects.Length + 1}\n0000000000 65535 f \n");
        foreach (int offset in offsets) source.Append(CultureInfo.InvariantCulture, $"{offset:D10} 00000 n \n");
        source.Append(CultureInfo.InvariantCulture,
            $"trailer\n<< /Size {objects.Length + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n");
        return new MemoryStream(Encoding.ASCII.GetBytes(source.ToString()));
    }
}
