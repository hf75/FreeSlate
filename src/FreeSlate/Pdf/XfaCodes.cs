using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Rendering;
using ZXing;
using ZXing.Common;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

// XFA 3.3 chapters 12 and 17. Encode the declared sequence of bytes first.
// A module grid never enters the image decoder or an external barcode service.
static partial class XfaCodes
{
    internal sealed record Symbol(BitMatrix Grid,double Aspect = 1,bool Linear = false,bool Postal = false,bool Separator = false,
        int[]? Heights = null,bool Hex = false);
    internal static bool GridKind(string kind) => kind is "maxicode" or "upsmaxicode" or "rss14expanded" or "rss14" or "rss14truncated" or "rss14stacked" or
        "rss14stackedomni" or "rss14limited" or "code49" or "postusimb" or "postus5zip" or "postusstandard" or
        "postusdpbc" or "postukrm4scc" or "postausstandard" or "postausreplypaid" or "postauscust2" or
        "postauscust3" or "qrcode" or "aztec" or "datamatrix" or "pdf417" or
        "pdf417macro" or "code93" or "codabar" or "ucc128" or "code128sscc" or "ucc128sscc" or "ucc128random";

    static Encoding EncodingFor(string code)
    {
        switch (code.ToLowerInvariant())
        {
            case "": case "none": case "utf-8": return new UTF8Encoding(false,true);
            case "utf-16": return new UnicodeEncoding(true,true,true);
            case "ucs-2": return new UnicodeEncoding(true,false,true);
            case "us-ascii": return Encoding.GetEncoding(20127,EncoderFallback.ExceptionFallback,DecoderFallback.ExceptionFallback);
            case "big-five": return PdfFdfDocument.Legacy(950);
            case "gbk": case "gb-2312": return PdfFdfDocument.Legacy(936);
            case "gb-18030": return PdfFdfDocument.Legacy(54936);
            case "shift-jis": return PdfFdfDocument.Legacy(932);
            case "ksc-5601": return PdfFdfDocument.Legacy(949);
        }
        if (code.StartsWith("iso-8859-",StringComparison.OrdinalIgnoreCase) &&
            int.TryParse(code.AsSpan(9),NumberStyles.None,CultureInfo.InvariantCulture,out int n) && n is >= 1 and <= 16)
            return n == 1 ? Encoding.GetEncoding(28591,EncoderFallback.ExceptionFallback,DecoderFallback.ExceptionFallback)
                : PdfFdfDocument.Legacy(28590+n);
        throw new NotSupportedException("Unsupported barcode encoding.");
    }

    static byte[] Payload(XElement control,string value)
    {
        string encoding = Attr(control,"charEncoding");
        if (encoding.Equals("ucs-2",StringComparison.OrdinalIgnoreCase) && value.Any(char.IsSurrogate))
            throw new InvalidDataException("Invalid UCS-2 data.");
        var codec = EncodingFor(encoding);
        byte[] raw = [..codec.GetPreamble(),..codec.GetBytes(value)];
        if (Attr(control,"dataPrep") is "" or "none") return raw;
        if (Attr(control,"dataPrep") != "flateCompress") throw new InvalidDataException("Invalid barcode preparation.");
        // XFA specifies a two-byte format identifier followed by RFC 1951.
        using var buffer = new MemoryStream();
        buffer.Write([0x81,1]);
        using (var compressor = new DeflateStream(buffer,CompressionLevel.Optimal,true))
            compressor.Write(raw);
        return buffer.ToArray();
    }

    internal static IReadOnlyList<Symbol> Encode(XElement control,string value)
    {
        if (value.Length is 0 or > 16384 || Child(control,"encrypt") != null) return [];
        try
        {
            var kind = Attr(control,"type").ToLowerInvariant();
            return kind switch
            {
                "maxicode" or "upsmaxicode" => Maxi(control,value,kind == "upsmaxicode"),
                "rss14expanded" or "rss14" or "rss14truncated" or "rss14stacked" or "rss14stackedomni" or "rss14limited" =>
                    DataBar(control,kind,value),
                "code49" => Code49(control,value),
                "qrcode" or "aztec" or "datamatrix" or "pdf417" or "pdf417macro" => Matrix(control,kind,Payload(control,value)),
                "code93" or "codabar" or "ucc128" or "code128sscc" or "ucc128sscc" or "ucc128random" =>
                    Simple(control,kind,value),
                _ when kind.StartsWith("post",StringComparison.Ordinal) && Attr(control,"dataPrep") is "" or "none" =>
                    PostalCode(kind,value),
                _ => []
            };
        }
        catch (Exception ex) when (ex is ArgumentException or System.FormatException or ZXing.FormatException or WriterException or InvalidOperationException
            or OverflowException or NotSupportedException or InvalidDataException or IndexOutOfRangeException or DivideByZeroException)
        {
            return [];
        }
    }

    static Dictionary<EncodeHintType,object> Hints() => new()
    {
        [EncodeHintType.MARGIN] = 0, [EncodeHintType.NO_PADDING] = true,
        [EncodeHintType.DISABLE_ECI] = true, [EncodeHintType.CHARACTER_SET] = "ISO-8859-1"
    };

    static IReadOnlyList<Symbol> Simple(XElement control,string kind,string data)
    {
        if (Attr(control,"dataPrep") is not ("" or "none") || data.Length > 256 || !data.All(char.IsAscii)) return [];
        var hints = Hints();
        var format = kind switch { "code93" => BarcodeFormat.CODE_93, "codabar" => BarcodeFormat.CODABAR, _ => BarcodeFormat.CODE_128 };
        if (format == BarcodeFormat.CODABAR)
        {
            string start = Attr(control,"startChar"), end = Attr(control,"endChar");
            if (start.Length > 1 || end.Length > 1) return [];
            if (start.Length != 0 || end.Length != 0)
                data = (start == "" ? "A" : start)+data+(end == "" ? "A" : end);
        }
        if (format == BarcodeFormat.CODE_128)
        {
            data = Gs1(data);
            if (kind is "code128sscc" or "ucc128sscc")
            {
                if (data.Length is 17 or 18) data = "00"+data;
                if (data.Length is not (19 or 20) || !data.StartsWith("00",StringComparison.Ordinal) || !data.All(char.IsAsciiDigit))
                    return [];
                var digit = XfaBarcode.Mod10(data[2..19]);
                if (data.Length == 20 && data[19] != digit) return [];
                if (data.Length == 19) data += digit;
            }
            data = "\u00f1"+data.Replace('\u001d','\u00f1');
        }
        var grid = new MultiFormatWriter().encode(data,format,0,1,hints);
        return [new(grid,Linear:true)];
    }

    static IReadOnlyList<Symbol> Matrix(XElement control,string kind,byte[] bytes)
    {
        var hints = Hints();
        int columns = Number(control,"dataColumnCount",-1);
        int rows = Number(control,"dataRowCount",-1);
        bool fixedSize = control.Attribute("dataColumnCount") != null || control.Attribute("dataRowCount") != null;
        if (fixedSize && (columns is <=0 or > 256 || rows is <=0 or > 256)) return [];
        var correction = Attr(control,"errorCorrectionLevel");
        int ecc = Number(control,"errorCorrectionLevel",-1);
        if (bytes.Length == 0) return [];
        var format = kind switch
        {
            "qrcode" => BarcodeFormat.QR_CODE, "datamatrix" => BarcodeFormat.DATA_MATRIX, "aztec" => BarcodeFormat.AZTEC,
            _ => BarcodeFormat.PDF_417
        };
        switch (format)
        {
            case BarcodeFormat.QR_CODE:
                if (bytes.Length > 7089) return [];
                hints[EncodeHintType.ERROR_CORRECTION] = correction.ToUpperInvariant() switch
                {
                    "" or "0" or "L" => ZXing.QrCode.Internal.ErrorCorrectionLevel.L,
                    "1" or "M" => ZXing.QrCode.Internal.ErrorCorrectionLevel.M,
                    "2" or "Q" => ZXing.QrCode.Internal.ErrorCorrectionLevel.Q,
                    "3" or "H" => ZXing.QrCode.Internal.ErrorCorrectionLevel.H,
                    _ => throw new ArgumentException("Invalid QR correction level.")
                };
                if (fixedSize)
                {
                    if (rows != columns || rows is < 21 or > 177 || (rows-17)%4 != 0) return [];
                    hints[EncodeHintType.QR_VERSION] = (rows-17)/4;
                }
                break;
            case BarcodeFormat.DATA_MATRIX:
                if (bytes.Length > 3116) return [];
                if (fixedSize)
                {
                    var dimension = new Dimension(columns,rows);
                    hints[EncodeHintType.MIN_SIZE] = hints[EncodeHintType.MAX_SIZE] = dimension;
                }
                break;
            case BarcodeFormat.AZTEC:
                if (bytes.Length > 4483 || correction != "" && ecc is < 0 or > 99) return [];
                if (ecc >= 0) hints[EncodeHintType.ERROR_CORRECTION] = ecc;
                if (fixedSize)
                {
                    if (columns != rows) return [];
                    int layers = Enumerable.Range(1,32).FirstOrDefault(n => 15+n*4+2*((6+2*n)/15) == rows);
                    if (rows is 15 or 19 or 23 or 27) layers = -((rows-11)/4);
                    if (layers == 0) return [];
                    hints[EncodeHintType.AZTEC_LAYERS] = layers;
                }
                break;
            default:
                if (bytes.Length > (kind == "pdf417macro" ? 8192 : 2710) || correction != "" && ecc is < 0 or > 8) return [];
                hints[EncodeHintType.PDF417_COMPACT] = Attr(control,"truncate") == "1";
                hints[EncodeHintType.PDF417_ASPECT_RATIO] = 1;
                if (ecc >= 0) hints[EncodeHintType.ERROR_CORRECTION] = ecc;
                if (fixedSize)
                {
                    if (columns > 30 || rows is < 3 or > 90 || columns*rows > 928) return [];
                    hints[EncodeHintType.PDF417_DIMENSIONS] = new ZXing.PDF417.Internal.Dimensions(columns,columns,rows,rows);
                }
                else if (Attr(control,"rowColumnRatio") is { Length: >0 } ratio)
                {
                    var parts = ratio.Split(':');
                    if (parts.Length != 2 || !float.TryParse(parts[0],CultureInfo.InvariantCulture,out float r) ||
                        !float.TryParse(parts[1],CultureInfo.InvariantCulture,out float c) ||
                        r/c is not (>= .01f and <= 100)) return [];
                    hints[EncodeHintType.PDF417_IMAGE_ASPECT_RATIO] = 17*c/(3*r);
                }
                break;
        }
        var result = new List<Symbol>();
        int block = kind == "pdf417macro" ? 650 : bytes.Length;
        int total = (bytes.Length+block-1)/block;
        for (int i = 0; i < total; i++)
        {
            if (kind == "pdf417macro")
            {
                int id = System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(System.Security.Cryptography.SHA256.HashData(bytes));
                hints[EncodeHintType.PDF417_MACRO_META_DATA] = new ZXing.PDF417.PDF417MacroMetadata
                {
                    SegmentIndex = i, SegmentCount = total, IsLastSegment = i == total-1,
                    FileId = (id/900).ToString("D3",CultureInfo.InvariantCulture)+(id%900).ToString("D3",CultureInfo.InvariantCulture)
                };
            }
            string text = Encoding.Latin1.GetString(bytes,i*block,Math.Min(block,bytes.Length-i*block));
            var grid = new MultiFormatWriter().encode(text,format,0,0,hints);
            if (fixedSize && (grid.Height != rows || format != BarcodeFormat.PDF_417 && grid.Width != columns)) return [];
            result.Add(new(grid,format == BarcodeFormat.PDF_417 ? 3 : 1));
        }
        return result;
    }
}

sealed partial class Interpreter
{
    int barcodeWork;

    void DrawXfaGrid(State s,XElement node,XElement control,string value,double x,double y,double w,double h)
    {
        if (w <= 0 || h <= 0) return;
        if ((barcodeWork += value.Length+100) > 2_000_000) throw new InvalidDataException("XFA barcode limit.");
        var symbols = XfaCodes.Encode(control,value);
        if (symbols.Count == 0) { file.Warnings.Add("Skipped unsupported or invalid XFA barcode"); return; }
        string location = Attr(control,"textLocation");
        double label = location == "none" || symbols.Count > 1 || symbols[0].Postal ? 0 : FontSize(node)*1.2;
        double slot = (h-label)/symbols.Count;
        var para = Child(node,"para");
        uint color = XfaColor(Child(Child(node,"font"),"fill"));
        double offset = 0;
        foreach (var symbol in symbols)
        {
            var grid = symbol.Grid;
            if (symbol.Hex)
            {
                DrawMaxi(s,node,control,value,grid,x,y,w,h,color);
                continue;
            }
            int rows = symbol.Heights?.Sum() ?? grid.Height;
            double gap = symbols.Count > 1 ? 4 : 0;
            double unit = Length(control,"moduleWidth",symbol.Linear ? w/grid.Width :
                Math.Min(w/grid.Width,slot/(rows*symbol.Aspect+gap)));
            double moduleHeight = Length(control,"moduleHeight",symbol.Linear ? slot/grid.Height : unit*symbol.Aspect);
            double width = grid.Width*unit;
            double height = rows*moduleHeight;
            if (!(height is > 0 and <= 1000000 && width is > 0 and <= 1000000) ||
                (barcodeWork += grid.Width*grid.Height) > 2_000_000)
            {
                file.Warnings.Add("Skipped unsupported or invalid XFA barcode");
                return;
            }
            double left = x+(Attr(para,"hAlign") switch { "center" => (w-width)/2, "right" => w-width, _ => 0 });
            double bottom = y+h-offset-slot-label+
                (Attr(para,"vAlign") switch { "middle" => (slot-height)/2, "bottom" => 0, _ => slot-height });
            bool above = location is "above" or "aboveEmbedded";
            if (!above) bottom += label;
            var path = new StringBuilder();
            double top = bottom+height;
            for (int j = 0; j < grid.Height; j++)
            {
                double row = moduleHeight*(symbol.Heights?[j] ?? 1);
                top -= row;
                for (int i = 0; i < grid.Width;)
                {
                    if (!grid[i,j]) { i++; continue; }
                    int start = i;
                    while (i < grid.Width && grid[i,j]) i++;
                    if (++barcodeRuns > 500000) throw new InvalidDataException("XFA barcode contour limit.");
                    path.Append(Rect(left+start*unit,top,(i-start)*unit,row));
                }
            }
            if (symbol.Separator && moduleHeight >= 2*unit)
                for (int j = 0; j <= grid.Height; j++)
                    path.Append(Rect(left,bottom+j*moduleHeight-unit/2,width,unit));
            Emit(s,new VectorPath(new(path.ToString(),s.Ctm),color));
            if (label > 0) XfaLabel(s,node,value,left,above ? bottom+height : bottom-label,width,label);
            offset += slot;
        }
    }
}
