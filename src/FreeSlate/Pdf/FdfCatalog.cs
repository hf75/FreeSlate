using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Presentation hints on a push-button field in a data file.</summary>
public sealed record PdfFdfIconFit(string ScaleWhen, string Scaling, double Left, double Bottom, bool FitBounds);

/// <summary>Option label and optional default appearance bytes. The bytes
/// describe an appearance. They are never evaluated as an expression.</summary>
public sealed record PdfFdfOption(string Text, string? AppearanceHex);

/// <summary>Script inventory. Parsing FDF neither evaluates scripts nor adds
/// their contents to a document or to the public inspection result.</summary>
public sealed record PdfFdfScripts(int DocumentCount, bool Before, bool After, bool AfterPermsReady);

public sealed partial class PdfFdfDocument
{
    /// <summary>Untrusted name of the requested browser frame.</summary>
    public string? Target { get; }
    public string FieldEncoding { get; }
    public PdfFdfScripts? Scripts { get; }

    string? StringValue(Dict dictionary,string key)
    {
        if (Source.Resolve(dictionary.Get(key)) is not { } value) return null;
        if (value is not byte[] data) throw new InvalidDataException($"Invalid FDF {key} string.");
        if (key != "Status") return Text(data,false);
        // Status is always PDFDocEncoding, independent of Encoding.
        if (data.Length > 4_194_304 || (remaining -= data.Length+1) < 0 ||
            data.Any(b => b is < 9 or 11 or 12 or >= 14 and <= 23 or 127 or 159 or 173))
            throw new InvalidDataException("Invalid FDF Status in PDFDocEncoding.");
        return PdfFile.DecodePdfDoc(data);
    }

    bool Boolean(Dict owner, string key, bool fallback) => Source.Resolve(owner.Get(key)) switch
    {
        null => fallback, bool value => value, _ => throw new InvalidDataException($"Invalid FDF {key} flag.")
    };

    static bool IsScript(object? item) => item is byte[] or Dict { Stream:not null };

    PdfFdfScripts? ReadScripts()
    {
        if (Source.Resolve(root.Get("JavaScript")) is not { } raw) return null;
        var scripts = Required(raw);
        bool Phase(string key)
        {
            if (Source.Resolve(scripts.Get(key)) is not { } value) return false;
            if (!IsScript(value)) throw new InvalidDataException("Invalid FDF script value.");
            return true;
        }
        var entries = Items(scripts,"Doc");
        if ((entries.Length & 1) != 0) throw new InvalidDataException("Expected FDF script pairs.");
        for (int i = 0; i < entries.Length; i += 2)
            if (Source.Resolve(entries[i]) is not string || !IsScript(Source.Resolve(entries[i+1])))
                throw new InvalidDataException("Invalid FDF script pair.");
        return new(entries.Length/2,Phase("Before"),Phase("After"),Phase("AfterPermsReady"));
    }

    PdfFdfAnnotation Annotation(object? raw)
    {
        var annotation = Required(raw);
        var ordinal = Source.Resolve(annotation.Get("Page"));
        if (!Source.IntegerValue(ordinal) || ordinal is not double p || p >= int.MaxValue)
            throw new InvalidDataException("Invalid FDF annotation page.");
        string type = Source.Name(annotation.Get("Subtype"));
        if (!Interpreter.KnownAnnotation(type) ||
            type is "Link" or "Movie" or "Widget" or "PrinterMark" or "Screen" or "TrapNet")
            throw new InvalidDataException("Invalid FDF annotation subtype.");
        var reply=StringValue(annotation,"IRT");
        var relation=Source.Resolve(annotation.Get("RT"));
        if (relation is not (null or "R" or "Group") || relation!=null && reply==null)
            throw new InvalidDataException("Invalid FDF annotation reply type.");
        return new PdfFdfAnnotation(1+(int)p,type,StringValue(annotation,"NM") ?? "",
            StringValue(annotation,"T") ?? "",StringValue(annotation,"Contents") ?? "")
        {
            Data = annotation, ReplyTo = reply, ReplyType = reply==null ? null : relation as string ?? "R"
        };
    }

    PdfFdfOption Option(object? raw)
    {
        var item = Source.Resolve(raw);
        if (item is byte[] bytes) return new(Text(bytes),null);
        if (item is not object?[] { Length:2 } pair || Source.Resolve(pair[0]) is not byte[] text ||
            Source.Resolve(pair[1]) is not byte[] appearance)
            throw new InvalidDataException("Invalid FDF choice option.");
        if ((remaining -= 2L*appearance.Length+1) < 0 || appearance.Length > 4_194_304)
            throw new InvalidDataException("FDF option appearance limit.");
        return new(Text(text),Convert.ToHexString(appearance));
    }

    PdfFdfIconFit? IconFit(Dict field)
    {
        if (Source.Resolve(field.Get("IF")) is not { } raw) return null;
        var icon = Required(raw);
        string scaleWhen = Source.Resolve(icon.Get("SW")) switch
        {
            null => "A", string s when s is "A" or "B" or "S" or "N" => s,
            _ => throw new InvalidDataException("Invalid FDF icon scale condition.")
        };
        string scaling = Source.Resolve(icon.Get("S")) switch
        {
            null => "P", string s when s is "A" or "P" => s,
            _ => throw new InvalidDataException("Invalid FDF icon scaling.")
        };
        double left = .5, bottom = .5;
        if (Source.Resolve(icon.Get("A")) is { } rawPosition)
        {
            if (rawPosition is not object?[] { Length: 2 } pair ||
                Source.Resolve(pair[0]) is not double x || Source.Resolve(pair[1]) is not double y ||
                !(x >= 0 && x <= 1 && y >= 0 && y <= 1))
                throw new InvalidDataException("Invalid FDF icon alignment.");
            if (scaling == "P") (left,bottom) = (x,y);
        }
        return new(scaleWhen,scaling,left,bottom,Boolean(icon,"FB",false));
    }

    (string[] States, PdfFdfPageReference[] References) Appearances(Dict field)
    {
        var direct = Source.Resolve(field.Get("AP"));
        var raw = direct ?? Source.Resolve(field.Get("APRef"));
        if (raw == null) return ([],[]);
        var ap = Required(raw);
        var states = new List<string>();
        var pages = new List<PdfFdfPageReference>();
        foreach (var state in new[] { "N","R","D" })
        {
            if (Source.Resolve(ap.Get(state)) is not { } item) continue;
            if (direct == null) pages.Add(NamedPage(item,state));
            else if (item is not Dict { Stream:not null })
                throw new InvalidDataException("Expected an FDF button appearance stream.");
            else states.Add(state);
        }
        if (direct==null && !pages.Any(p=>p.Appearance=="N"))
            throw new InvalidDataException("Missing normal FDF button appearance reference.");
        if (direct != null && !states.Contains("N"))
            throw new InvalidDataException("Missing normal FDF button appearance.");
        return (states.ToArray(),pages.ToArray());
    }
}
