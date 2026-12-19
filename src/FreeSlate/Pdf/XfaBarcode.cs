using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Rendering;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

// XFA 3.3, Using Barcodes (ch. 12) and Template Reference (ch. 17).
// Alternating ink and space runs, starting with ink, measured in narrow modules.
// The template author reserves any quiet zones outside the symbol.
sealed partial class XfaBarcode
{
    readonly List<double> runs = [];
    string legend = "";
    double capacity;
    double ratio = 3;

    void Append(string widths)
    {
        foreach (char width in widths) runs.Add(width - '0');
    }

    internal static char Mod10(string digits)
    {
        int sum = 0, weight = 3;
        for (int i = digits.Length - 1; i >= 0; i--)
        {
            sum += weight * (digits[i] - '0');
            weight = 4 - weight;
        }
        return (char)('0' + (10 - sum % 10) % 10);
    }

    // ISO/IEC 15420. A and C share the same run lengths with opposite
    // starting polarity. B reverses the lengths of A.
    static readonly string[] Digits = ["3211", "2221", "2122", "1411", "1132", "1231", "1114", "1312", "1213", "3112"];
    static readonly string[] Parity = ["AAAAAA", "AABABB", "AABBAB", "AABBBA", "ABAABB", "ABBAAB", "ABBBAA", "ABABAB", "ABABBA", "ABBABA"];

    void RetailDigit(char digit, bool reverse)
    {
        string widths = Digits[digit - '0'];
        if (!reverse) Append(widths);
        else for (int i = 3; i >= 0; i--) runs.Add(widths[i] - '0');
    }

    bool Retail(string kind, string data, bool print)
    {
        int count = kind switch { "ean8" => 8, "upca" => 12, _ => 13 };
        if (data.Length < count - 1 || data.Length > count || !data.All(char.IsAsciiDigit)) return false;
        char check = Mod10(data[..(count - 1)]);
        if (data.Length == count && data[^1] != check) return false;
        if (data.Length != count)
        {
            data += check;
            if (print) legend += check;
        }
        if (kind == "upca") data = "0" + data;
        string order = count == 8 ? "AAAA" : Parity[data[0] - '0'];
        Append("111");
        for (int i = 0; i < order.Length; i++)
            RetailDigit(data[i + (count == 8 ? 0 : 1)], order[i] == 'B');
        Append("11111");
        foreach (char digit in data[^order.Length..]) RetailDigit(digit, false);
        Append("111");
        return true;
    }

    // ISO/IEC 15417, Table 1, symbol values 0..106 (last entry is Stop).
    static readonly string[] Code128 = [
        "212222","222122","222221","121223","121322","131222","122213","122312","132212","221213",
        "221312","231212","112232","122132","122231","113222","123122","123221","223211","221132",
        "221231","213212","223112","312131","311222","321122","321221","312212","322112","322211",
        "212123","212321","232121","111323","131123","131321","112313","132113","132311","211313",
        "231113","231311","112133","112331","132131","113123","113321","133121","313121","211331",
        "231131","213113","213311","213131","311123","311321","331121","312113","312311","332111",
        "314111","221411","431111","111224","111422","121124","121421","141122","141221","112214",
        "112412","122114","122411","142112","142211","241211","221114","413111","241112","134111",
        "111242","121142","121241","114212","124112","124211","411212","421112","421211","212141",
        "214121","412121","111143","111341","131141","114113","114311","411113","411311","113141",
        "114131","311141","411131","211412","211214","211232","2331112"
    ];

    bool Encode128(string kind, string data, int length)
    {
        // Restrict explicit sets to their permitted inputs. Automatic selection
        // changes sets at digit runs and at ASCII control characters.
        bool auto = kind == "code128";
        if (data.Any(c => c > 127) || kind == "code128a" && data.Any(c => c > 95) ||
            kind == "code128b" && data.Any(c => c < 32) ||
            kind == "code128c" && (data.Length % 2 != 0 || !data.All(char.IsAsciiDigit))) return false;
        int set = kind switch { "code128a" => 0, "code128c" => 2, _ => 1 };
        int sum = 0, position = 0;
        void Symbol(int index)
        {
            Append(Code128[index]);
            sum = (sum + Math.Max(1, position++) * index) % 103;
        }
        for (int i = 0; i < data.Length;)
        {
            int next = set;
            if (auto)
            {
                int digits = 0;
                while (digits < 4 && i + digits < data.Length && char.IsAsciiDigit(data[i + digits])) digits++;
                if (digits >= 4 || digits >= 2 && (set == 2 || data.Length == 2)) next = 2;
                else if (data[i] < 32) next = 0;
                else if (set == 2 || data[i] > 95) next = 1;
            }
            if (i == 0) Symbol(103 + next);
            else if (next != set) Symbol(101 - next);
            set = next;
            if (set == 2)
            {
                Symbol(10 * (data[i] - '0') + data[i + 1] - '0');
                i += 2;
            }
            else Symbol((data[i++] + 64) % 96);
        }
        Append(Code128[sum]);
        Append(Code128[106]);
        if (length > 0) capacity = 35 + 11 * (kind == "code128c" ? (length + 1) / 2 : length);
        return true;
    }

    // ISO/IEC 16390 and 16388. Each digit has two wide bars out of
    // five, with weights 1, 2, 4, 7, 0. Zero uses the 4+7 pair.
    static readonly int[] Wide = [12, 17, 18, 3, 20, 5, 6, 24, 9, 10];
    void Element(int mask, int index) => runs.Add((mask & (1 << index)) != 0 ? ratio : 1);

    bool Interleaved(string data, bool check, bool print, int length)
    {
        if (!data.All(char.IsAsciiDigit)) return false;
        if (check)
        {
            data += Mod10(data);
            if (print) legend += data[^1];
        }
        if (data.Length % 2 != 0) data = "0" + data;
        Append("1111");
        for (int i = 0; i < data.Length; i += 2)
            for (int k = 0; k < 5; k++)
            {
                Element(Wide[data[i] - '0'], k);
                Element(Wide[data[i + 1] - '0'], k);
            }
        runs.Add(ratio);
        Append("11");
        if (length > 0) capacity = 6 + ratio + 2 * ((length + (check ? 2 : 1)) / 2) * (3 + 2 * ratio);
        return true;
    }

    const string Symbols = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ-. $/+%";

    void Letter(char value)
    {
        int index = Symbols.IndexOf(value);
        int bars, spaces;
        if (index >= 39)
        {
            bars = 0;
            spaces = 15 ^ (1 << (42 - index));
        }
        else
        {
            bars = Wide[index < 10 ? Math.Max(0, index) : (index + 1) % 10];
            spaces = index switch { -1 => 1, < 10 => 2, < 20 => 4, < 30 => 8, _ => 1 };
        }
        for (int i = 0; i < 5; i++)
        {
            Element(bars, i);
            if (i < 4) Element(spaces, i);
        }
    }

    bool Encode39(string data, bool check, bool print, int length)
    {
        int sum = 0;
        Letter('*');
        foreach (char c in data)
        {
            int value = Symbols.IndexOf(c);
            if (value < 0) return false;
            sum += value;
            runs.Add(1);
            Letter(c);
        }
        if (check)
        {
            char digit = Symbols[sum % 43];
            runs.Add(1);
            Letter(digit);
            if (print) legend += digit;
        }
        runs.Add(1);
        Letter('*');
        if (length > 0) capacity = (length + (check ? 3 : 2)) * (7 + 3 * ratio) - 1;
        return true;
    }

    static double Ratio(string ratio)
    {
        if (ratio == "") return 3;
        var parts = ratio.Split(':');
        static double Parse(string part) => double.TryParse(part, NumberStyles.AllowDecimalPoint,
            CultureInfo.InvariantCulture, out double n) && n > 0 ? n : double.NaN;
        return parts.Length switch { 1 => Parse(parts[0]), 2 => Parse(parts[0]) / Parse(parts[1]), _ => double.NaN };
    }

    public static bool Draw(XElement control, string data, double w, out string text, out double units, out List<double> widths)
    {
        text = "";
        units = 0;
        widths = [];
        if (data.Length is 0 or > 1024 || w <= 0 || Child(control, "encrypt") != null ||
            Attr(control, "dataPrep") is not ("" or "none") ||
            Attr(control, "charEncoding").ToLowerInvariant() is not ("" or "utf-8" or "us-ascii" or "iso-8859-1")) return false;
        string kind = Attr(control, "type").ToLowerInvariant();
        string check = Attr(control, "checksum");
        bool print = Attr(control, "printCheckDigit") == "1";
        int length = Math.Clamp(Number(control, "dataLength"), 0, 100000);
        var code = new XfaBarcode { legend = data };
        if (kind is "code3of9" or "code3of9extended" or "logmars" or "code2of5interleaved" or
            "code2of5industrial" or "code2of5matrix" or "code2of5standard")
        {
            string ratio = Attr(control, "wideNarrowRatio");
            if (ratio.Length > 48 || !((code.ratio = Ratio(ratio)) is >= 2 and <= 3)) return false;
        }
        bool success = kind switch
        {
            "fim" => code.FacingMark(data),
            "msi" => code.Msi(data,check,print,length),
            "plessey" => code.Plessey(data,print,length),
            "telepen" => code.Telepen(data,length),
            "code11" => code.CodeEleven(data,check,print,length),
            "code3of9extended" when check is "" or "auto" or "none" => code.Extended39(data,check == "auto",print,length),
            "logmars" when data.Length <= 30 => code.Encode39(data,check == "auto",print,length),
            "code2of5matrix" or "code2of5standard" or "code2of5industrial" when check is "" or "none" or "auto" or "1mod10" =>
                code.TwoFive(data,kind == "code2of5industrial",check is "auto" or "1mod10",print,length),
            "upce" => code.ShortRetail(data,print),
            "upcapwcd" or "ean13pwcd" => code.Retail(kind[..^4],data,print),
            "ean13add2" or "ean13add5" or "ean8add2" or "ean8add5" or "upcaadd2" or "upcaadd5" or
                "upceadd2" or "upceadd5" or "upcean2" or "upcean5" => code.Supplement(kind,data,print),
            "ean13" or "ean8" or "upca" => code.Retail(kind, data, print),
            "code128" or "code128a" or "code128b" or "code128c" => code.Encode128(kind, data, length),
            "code3of9" when check is "" or "none" or "auto" => code.Encode39(data, check == "auto", print, length),
            "code2of5interleaved" when check is "" or "none" or "auto" or "1mod10" =>
                code.Interleaved(data, check is "auto" or "1mod10", print, length),
            _ => false
        };
        if (!success) return false;
        widths = code.runs;
        units = Length(control, "moduleWidth", w / (code.capacity > 0 ? code.capacity : widths.Sum()));
        text = code.legend;
        return units > 0 && units * widths.Sum() <= 1e6;
    }
}

sealed partial class Interpreter
{
    int barcodeRuns;

    void DrawXfaBarcode(State s, XElement node, XElement control, string current, double x, double y, double w, double h)
    {
        if (current.Length == 0) return;
        if (XfaCodes.GridKind(Attr(control,"type").ToLowerInvariant()))
        {
            DrawXfaGrid(s,node,control,current,x,y,w,h);
            return;
        }
        string location = Attr(control, "textLocation");
        double label = location == "none" ? 0 : FontSize(node) * 1.2;
        double height = Length(control, "moduleHeight", h - label);
        if (height <= 0 || !XfaBarcode.Draw(control, current, w, out string legend, out double unit, out var runs)
            || (barcodeRuns += runs.Count) > 500000)
        {
            file.Warnings.Add("Skipped unsupported or invalid XFA barcode");
            return;
        }
        var para = Child(node, "para");
        double width = runs.Sum() * unit;
        x += Attr(para, "hAlign") switch { "center" => (w - width) / 2, "right" => w - width, _ => 0 };
        y += Attr(para, "vAlign") switch { "middle" => (h - height - label) / 2, "bottom" => 0, _ => h - height - label };
        bool above = location is "above" or "aboveEmbedded";
        var path = new StringBuilder();
        double offset = 0;
        for (int i = 0; i < runs.Count; i++)
        {
            if (i % 2 == 0) path.Append(Rect(x + offset * unit, y + (above ? 0 : label), runs[i] * unit, height));
            offset += runs[i];
        }
        Emit(s, new VectorPath(new(path.ToString(), s.Ctm), XfaColor(Child(Child(node, "font"), "fill"))));
        if (label > 0) XfaLabel(s, node, legend, x, above ? y + height : y, width, label);
    }
}
