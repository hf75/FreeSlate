using System.Text;
using System.Xml;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Set an XHTML rich value and its matching plain text. Active
    /// markup, external styles and programmatic attributes are not accepted.</summary>
    public void SetFieldRichText(string name,string xhtml)
    {
        ArgumentNullException.ThrowIfNull(xhtml);
        var field = Binding(name).Field;
        if (field.Type != "Tx" || (field.Flags & (1 << 25)) == 0 || IsPassword(field))
            throw new InvalidOperationException("Expected a PDF rich text field.");
        var plain = RichPlainText(xhtml);
        SetValues(name,[plain],false,rich:xhtml);
    }

    static string RichPlainText(string xhtml)
    {
        using var reader = XmlReader.Create(new StringReader(xhtml.TrimStart('\ufeff')),new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 1_048_576
        });
        return RichPlainText(reader,false);
    }

    internal static string RichPlainText(XmlReader reader,bool fragments)
    {
        var result = new StringBuilder();
        bool root = fragments, para = false, space = false;
        int visits = 100000;
        while (reader.Read())
        {
            if (--visits < 0 || reader.Depth > 64) throw new InvalidDataException("PDF rich text limit.");
            switch (reader.NodeType)
            {
                case XmlNodeType.Element:
                    string tag = reader.LocalName;
                    if (reader.NamespaceURI is not ("" or "http://www.w3.org/1999/xhtml") ||
                        !fragments && reader.Depth == 0 && tag is not ("body" or "html") ||
                        tag is not ("html" or "body" or "p" or "div" or "span" or "br" or "li" or "ol" or "ul" or
                            "a" or "b" or "strong" or "i" or "em" or "sub" or "sup" or "u" or "s" or "strike"))
                        throw new InvalidDataException("Unexpected PDF rich text element.");
                    if (tag == "body") root = true;
                    if (tag is "li" or "p" or "div") para = result.Length > 0;
                    if (tag == "br") { result.Append('\r'); para = space = false; }
                    if (reader.MoveToFirstAttribute())
                    {
                        do
                        {
                            if (reader.NamespaceURI == "http://www.w3.org/2000/xmlns/") continue;
                            string v = reader.Value;
                            if (reader.LocalName is not ("style" or "href" or "lang" or "space" or "type" or "start" or
                                "APIVersion" or "spec" or "contentType" or "dir") ||
                                reader.LocalName == "style" && (!PdfRichText.Declarations(v) || v.Contains('@') || v.Contains('\\') ||
                                    v.Contains("url",StringComparison.OrdinalIgnoreCase) || v.Contains("expression",StringComparison.OrdinalIgnoreCase)) ||
                                reader.LocalName == "href" && (!Uri.TryCreate(v,UriKind.Absolute,out var uri) ||
                                    uri.Scheme is not ("http" or "https" or "mailto") || v.Any(char.IsControl)))
                                throw new InvalidDataException("Unexpected PDF rich text attribute.");
                        } while (reader.MoveToNextAttribute());
                        reader.MoveToElement();
                    }
                    break;
                case XmlNodeType.EndElement:
                    if (reader.LocalName is "p" or "li" or "div") para = result.Length > 0;
                    break;
                case XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.SignificantWhitespace or XmlNodeType.Whitespace:
                    foreach (char c in reader.Value)
                    {
                        if (reader.XmlSpace != XmlSpace.Preserve && c is ' ' or '\n' or '\r' or '\t')
                        {
                            space = result.Length != 0 && result[^1] != '\r';
                            continue;
                        }
                        if (para) result.Append('\r');
                        else if (space) result.Append(' ');
                        para = space = false;
                        result.Append(c);
                    }
                    break;
                case XmlNodeType.ProcessingInstruction: throw new InvalidDataException("Active PDF rich text.");
            }
        }
        if (!root) throw new InvalidDataException("Expected a rich text body.");
        return result.ToString();
    }

    /// <summary>Import field data as one transaction. File specifications,
    /// appearances, scripts, differences and changes to permissions require
    /// separate application decisions. The returned catalog can be inspected.</summary>
    public PdfFdfDocument ReadFdf(Stream input)
    {
        if (!AccessRights.CanFillForms) throw new UnauthorizedAccessException("PDF permissions prohibit form filling.");
        var data = PdfFdfDocument.Open(input);
        ImportFdf(data);
        return data;
    }

    public void ImportFdf(PdfFdfDocument data)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(data);
        if (data.Pages.Count!=0)
            throw new NotSupportedException("Importing FDF pages requires a separate copy with WriteFdfPages.");
        ImportFdfValues(data.Fields);
    }

    void ImportFdfValues(IEnumerable<PdfFdfField> items,CancellationToken cancellationToken=default)
    {
        if (!AccessRights.CanFillForms) throw new UnauthorizedAccessException("PDF permissions prohibit form filling.");
        if (inActionCallback) throw new InvalidOperationException("Reentrant PDF field edit.");
        var prior = CaptureFields();
        try
        {
            foreach (var item in items)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (item.Values == null && item.RichText == null) continue;
                var field = Binding(item.Name).Field;
                if (IsPassword(field) || xfaByName.GetValueOrDefault(item.Name)?.Private == true)
                    throw new InvalidDataException("FDF cannot set a password field.");
                if (!CanFill(field) && item.RichText == null && item.Values != null && item.Values.SequenceEqual(field.Values))
                    continue;
                if (item.RichText != null && (field.Flags & (1 << 25)) != 0)
                    SetFieldRichText(item.Name,item.RichText);
                else
                {
                    var values = item.Values?.ToArray() ?? [RichPlainText(item.RichText!)];
                    if (field.Type == "Ch")
                    {
                        var indices = new ChoiceItems(field.Choices,field.ExportValues).Match(values,[]);
                        if (indices.Length == values.Length)
                        {
                            SetFieldSelection(item.Name,indices);
                            continue;
                        }
                    }
                    SetFieldValues(item.Name,values);
                }
            }
        }
        catch
        {
            RestoreFields(prior);
            throw;
        }
    }
}
