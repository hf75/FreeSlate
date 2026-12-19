using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

/// <summary>
/// Adobe Type 1 Font Format, chapters 5-8. Read the conventional dictionaries and
/// encrypted CharStrings only. PostScript procedures in a font are never executed.
/// </summary>
sealed class PdfType1
{
    readonly Dictionary<string, uint> ids = [];
    readonly Dictionary<int, byte[]> subroutines = [];
    readonly List<byte[]> programs = [[]];
    readonly Dictionary<uint, (string Path, double Width)> drawn = [];
    readonly double[] matrix = [0.001, 0, 0, 0.001, 0, 0];
    readonly List<double> weights = [];
    public bool AsciiEncrypted { get; }
    public bool FixedTrailer { get; }

    // Keep the three logical portions separate. A PDF may omit the
    // fixed part. Supply it without extending the encrypted range or
    // allocating another copy of the complete font.
    static readonly byte[] DefaultTrailer=Encoding.ASCII.GetBytes(
        "\n"+string.Concat(Enumerable.Repeat(new string('0',64)+"\n",8))+"cleartomark\n");

    static bool Trailer(ReadOnlySpan<byte> tail)
    {
        if (tail.IsEmpty) tail=DefaultTrailer;
        int zeros=0,p=0;
        while (p<tail.Length)
        {
            if (tail[p]=='0') zeros++;
            else if (tail[p] is not (9 or 10 or 13 or 32)) break;
            p++;
        }
        if (zeros!=512 || p==0 || tail[p-1]=='0') return false;
        // A comment can precede the operator. Do not execute any data
        // after it, including an optional restore sequence.
        while (p<tail.Length && tail[p]=='%')
        {
            while (p<tail.Length && tail[p] is not (10 or 13)) p++;
            while (p<tail.Length && Space(tail[p])) p++;
        }
        ReadOnlySpan<byte> op="cleartomark"u8;
        int end=p+op.Length;
        return tail[p..].StartsWith(op) && (end==tail.Length || Space(tail[end]) ||
            "(){}[]<>/%"u8.Contains(tail[end]));
    }

    public string? PostScriptName { get; }
    public bool MultipleMaster => weights.Count > 1;
    public Action<string>? Warning { get; set; }
    public readonly string[] EncodingNames = PdfFontTables.Standard.ToArray();

    public uint Glyph(string name) => ids.GetValueOrDefault(name);

    static bool Space(byte b) => b is 0 or 9 or 10 or 12 or 13 or 32;
    static int Hex(byte b) => b switch
    {
        >= 48 and <= 57 => b - 48, >= 65 and <= 70 => b - 55, >= 97 and <= 102 => b - 87, _ => -1
    };

    static byte[] Decrypt(ReadOnlySpan<byte> data, int key, int skip)
    {
        if (skip == -1) return data.ToArray();
        if (skip < 0 || data.Length < skip) throw new InvalidDataException("Type 1 lenIV.");
        byte[] plain = new byte[data.Length - skip];
        for (int i = 0; i < data.Length; i++)
        {
            if (i >= skip) plain[i - skip] = (byte)(data[i] ^ key >> 8);
            key = ((data[i] + key) * 52845 + 22719) & 65535;
        }
        return plain;
    }

    ref struct Tokens(ReadOnlySpan<byte> data)
    {
        readonly ReadOnlySpan<byte> bytes = data;
        int pos;

        public ReadOnlySpan<byte> Binary(int length)
        {
            if (pos >= bytes.Length || !Space(bytes[pos++])) throw new InvalidDataException("Type 1 data separator.");
            if (length < 0 || length > bytes.Length - pos) throw new InvalidDataException("Truncated Type 1 data.");
            var result = bytes.Slice(pos, length);
            pos += length;
            return result;
        }

        public string Next()
        {
            while (pos < bytes.Length)
            {
                byte c = bytes[pos++];
                if (Space(c)) continue;
                if (c == '%')
                {
                    while (pos < bytes.Length && bytes[pos] is not (10 or 13)) pos++;
                    continue;
                }
                if (c == '(')
                {
                    for (int depth = 1; pos < bytes.Length && depth > 0;)
                        switch (bytes[pos++])
                        {
                            case (byte)'\\': pos++; break;
                            case (byte)'(': depth++; break;
                            case (byte)')': depth--; break;
                        }
                    continue;
                }
                int start = pos - 1;
                if (!"{}[]<>)"u8.Contains(c))
                    while (pos < bytes.Length && !Space(bytes[pos]) && !"(){}[]<>/%"u8.Contains(bytes[pos])) pos++;
                if (pos - start > 512) throw new InvalidDataException("Type 1 token.");
                return Encoding.Latin1.GetString(bytes[start..pos]);
            }
            return "";
        }
    }

    public PdfType1(byte[] program, int length1, int length2)
    {
        ReadOnlySpan<byte> data = program;
        if (data.Length >= 2 && data[0] == 128 && data[1] == 1)
        {
            // Some producers leave the original PFB segment headers in the stream.
            using var joined = new MemoryStream();
            length1 = 0; length2 = 0;
            while (data.Length >= 6 && data[0] == 128 && data[1] is 1 or 2)
            {
                int size = BinaryPrimitives.ReadInt32LittleEndian(data[2..]);
                if (data[1] == 1 && length2 > 0) break;
                if (data[1] == 1) length1 += size;
                else length2 += size;
                joined.Write(data.Slice(6, size));
                data = data[(6 + size)..];
            }
            data = joined.ToArray();
        }
        if (length1 <= 0 || length1 > data.Length)
        {
            int marker = data.IndexOf("eexec"u8);
            length1 = marker == -1 ? data.Length : marker + 5;
            while (length1 < data.Length && Space(data[length1])) length1++;
        }
        var header = new Tokens(data[..length1]);
        for (int i = 0; i < 100000; i++)
        {
            string word = header.Next();
            if (word is "" or "eexec" or "/CharStrings" or "/Subrs") break;
            if (word == "/FontName" && header.Next() is string fontName && fontName.StartsWith('/'))
                PostScriptName = fontName[1..];
            if (word == "/Encoding")
            {
                string kind = header.Next();
                if (kind == "ExpertEncoding") PdfFontTables.Expert.CopyTo(EncodingNames, 0);
                if (int.TryParse(kind, out _) || kind == "[") Array.Fill(EncodingNames, ".notdef");
                if (kind == "[")
                    for (int j = 0; j < EncodingNames.Length; j++)
                    {
                        string entry = header.Next();
                        if (!entry.StartsWith('/')) break;
                        EncodingNames[j] = entry[1..];
                    }
            }
            if (word == "dup" && int.TryParse(header.Next(), out int code) && (uint)code <= 255)
            {
                string name = header.Next();
                if (name.StartsWith('/')) EncodingNames[code] = name[1..];
            }
            if (word == "/WeightVector" && header.Next() is "[" or "{")
            {
                weights.Clear();
                while (weights.Count < 16 && double.TryParse(header.Next(), NumberStyles.Float,
                    CultureInfo.InvariantCulture, out double weight) && double.IsFinite(weight)) weights.Add(weight);
            }
            if (word == "/FontMatrix" && header.Next() is "[" or "{")
                for (int j = 0; j < 6; j++)
                {
                    if (!double.TryParse(header.Next(), NumberStyles.Float, CultureInfo.InvariantCulture, out double n)
                        || !double.IsFinite(n) || Math.Abs(n) > 10000) throw new InvalidDataException("Type 1 FontMatrix.");
                    matrix[j] = n;
                }
        }
        if (length1 == data.Length) ReadPrograms(data);
        else
        {
            ReadOnlySpan<byte> encrypted = data[length1..];
            if (length2>0 && length2<=encrypted.Length)
            {
                FixedTrailer=Trailer(encrypted[length2..]);
                encrypted=encrypted[..length2];
            }
            if (encrypted.Length >= 4 && Hex(encrypted[0]) >= 0 && Hex(encrypted[1]) >= 0 &&
                Hex(encrypted[2]) >= 0 && Hex(encrypted[3]) >= 0)
            {
                // ASCII (PFA) form of the encrypted section.
                AsciiEncrypted = true;
                byte[] binary = new byte[encrypted.Length / 2];
                int high = -1, index = 0;
                foreach (byte b in encrypted)
                {
                    if (Space(b)) continue;
                    int nibble = Hex(b);
                    if (nibble < 0) break;
                    if (high == -1) high = nibble;
                    else { binary[index++] = (byte)(high * 16 + nibble); high = -1; }
                }
                encrypted = binary.AsSpan(0, index);
            }
            ReadPrograms(Decrypt(encrypted, 55665, 4));
        }
        if (ids.Count == 0) throw new InvalidDataException("Missing Type 1 CharStrings.");
    }

    void ReadPrograms(ReadOnlySpan<byte> data)
    {
        var tokens = new Tokens(data);
        int lenIV = 4;
        bool chars = false;
        string previous = "", key = "";
        var read = new HashSet<string>(StringComparer.Ordinal) { "RD", "-|" };
        // A producer can rename the conventional currentfile/readstring
        // procedure. Recognise its shape, never evaluate its definition.
        string? procedure = null;
        int procedureLength = 0;
        for (int i = 0; i < 1000000; i++)
        {
            string word = tokens.Next();
            if (word == "" || chars && word == "end") break;
            if (word == "/lenIV") lenIV = int.Parse(tokens.Next(), CultureInfo.InvariantCulture);
            if (word == "/CharStrings") chars = true;
            if (word == "{" && previous.StartsWith('/') && read.Count < 32)
            {
                procedure = previous[1..];
                procedureLength = 0;
            }
            else if (procedure != null)
            {
                if (word == "}" || ++procedureLength > 16) procedure = null;
                else if (word == "readstring" && previous == "exch")
                {
                    read.Add(procedure);
                    procedure = null;
                }
            }
            if (read.Contains(word) && int.TryParse(previous, out int length))
            {
                if (length is < 0 or > 65535) throw new InvalidDataException("Type 1 CharString length.");
                var bytes = Decrypt(tokens.Binary(length), 4330, lenIV);
                if (chars && key.StartsWith('/'))
                {
                    if (programs.Count >= 65536) throw new InvalidDataException("Type 1 glyph count.");
                    if (key == "/.notdef") { ids[key[1..]] = 0; programs[0] = bytes; }
                    else { ids[key[1..]] = (uint)programs.Count; programs.Add(bytes); }
                }
                else if (int.TryParse(key, out int id) && (uint)id <= 65535) subroutines[id] = bytes;
            }
            key = previous;
            previous = word;
        }
    }

    public (string Path, double Width) Draw(uint glyph)
    {
        if (drawn.TryGetValue(glyph, out var saved)) return saved;
        var interpreter = new CharString(this);
        try
        {
            interpreter.Execute(programs[(int)glyph]);
            saved = (interpreter.Path.ToString(), interpreter.Width);
        }
        catch (Exception ex) when (ex is InvalidDataException or IndexOutOfRangeException or ArgumentOutOfRangeException)
        {
            Warning?.Invoke("Invalid Type 1 CharString. Using .notdef.");
            saved = glyph != 0 && programs[0].Length != 0 ? Draw(0) : ("", 0);
        }
        return drawn[glyph] = saved;
    }

    public string? Check(ref int budget, CancellationToken token, Dictionary<string,double> metrics)
    {
        foreach (var (name, id) in ids)
        {
            token.ThrowIfCancellationRequested();
            var interpreter = new CharString(this);
            try
            {
                interpreter.Execute(programs[(int)id]);
                metrics.Add(name,interpreter.Width);
            }
            catch (Exception ex) when (ex is InvalidDataException or IndexOutOfRangeException or ArgumentOutOfRangeException)
            {
                return name;
            }
            finally
            {
                budget -= interpreter.Operations;
            }
            if (budget < 0) throw new InvalidDataException("PDF Type 1 validation limit.");
        }
        return null;
    }

    sealed class CharString(PdfType1 font)
    {
        readonly double[] args = new double[48];
        readonly Stack<double> results = new();
        readonly List<(double X, double Y)> flex = [];
        double x, y, offsetX, offsetY;
        int top, operations;
        bool open, flexing, metrics;
        public int Operations => operations;
        public void Execute(byte[] bytes)
        {
            if (!Run(bytes, 0) || flexing || !metrics)
                throw new InvalidDataException("Incomplete Type 1 CharString.");
        }
        public readonly StringBuilder Path = new();
        public double Width { get; private set; }

        void Point(string command, double px, double py)
        {
            var m = font.matrix;
            double a = 1000 * (px * m[0] + py * m[2] + m[4]);
            double b = -1000 * (px * m[1] + py * m[3] + m[5]);
            if (!double.IsFinite(a + b) || Math.Abs(a) > 1e8 || Math.Abs(b) > 1e8)
                throw new InvalidDataException("Type 1 point.");
            Path.Append(CultureInfo.InvariantCulture, $"{command}{a:0.###} {b:0.###}");
        }

        void Move(double dx, double dy)
        {
            x += dx; y += dy;
            if (!flexing) { Point("M", x, y); open = true; }
        }

        void Line(double dx, double dy)
        {
            if (!open) Move(0, 0);
            Point("L", x += dx, y += dy);
        }

        void Curve(double a, double b, double c, double d, double e, double f)
        {
            if (!open) Move(0, 0);
            Point("C", x += a, y += b);
            Point(" ", x += c, y += d);
            Point(" ", x += e, y += f);
        }

        void OtherSubr()
        {
            int subr = (int)args[--top], count = (int)args[--top];
            if (count < 0 || count > top) throw new InvalidDataException("Type 1 OtherSubr arguments.");
            top -= count;
            switch (subr)
            {
                case 1 when count == 0 && !flexing:
                    if (!open) Move(0, 0);
                    flex.Clear(); flexing = true;
                    break;
                case 2 when count == 0 && flexing && flex.Count < 7: flex.Add((x, y)); break;
                case 0 when count == 3 && flexing && flex.Count == 7:
                    // Keep the unhinted outline independent of the page's
                    // zoom and raster size. Point zero is only the reference.
                    flexing = false;
                    for (int i = 1; i < 7; i++) Point(i is 1 or 4 ? "C" : " ", flex[i].X, flex[i].Y);
                    results.Push(args[top + 2]); results.Push(args[top + 1]);
                    break;
                case 3 when count == 1: results.Push(args[top]); break; // hint replacement
                case 12 or 13 when count <= 22: break; // counter control
                case 0 or 1 or 2 or 3 or 12 or 13: throw new InvalidDataException("Type 1 OtherSubr.");
                case >= 14 and <= 18 when font.weights.Count > 0:
                    // Adobe TN 5015 §3.13. The first master gives absolute
                    // positions, followed by one vector of deltas per coordinate.
                    int values = subr == 18 ? 6 : subr - 13;
                    if (count != values * font.weights.Count) throw new InvalidDataException("Type 1 blend.");
                    for (int i = values - 1; i >= 0; i--)
                    {
                        double blended = args[top + i];
                        int delta = top + values + i * (font.weights.Count - 1);
                        for (int j = 1; j < font.weights.Count; j++)
                            blended += args[delta + j - 1] * font.weights[j];
                        results.Push(blended);
                    }
                    break;
                default:
                    // Preserve operands for a private OtherSubr without
                    // running PostScript supplied by a font.
                    if (results.Count + count > 48) throw new InvalidDataException("Type 1 result stack.");
                    for (int i = count - 1; i >= 0; i--) results.Push(args[top + i]);
                    break;
            }
        }

        void Component(int code, double dx, double dy, int depth)
        {
            if ((uint)code >= 256 || !font.ids.TryGetValue(PdfFontTables.Standard[code], out uint glyph))
                throw new InvalidDataException("Missing Type 1 component.");
            x = offsetX = dx; y = offsetY = dy;
            top = 0; open = false; results.Clear();
            if (!Run(font.programs[(int)glyph], depth + 1, true))
                throw new InvalidDataException("Incomplete Type 1 component.");
        }

        // endchar in a Subr terminates the glyph. return only terminates
        // the Subr. A metrics operator in a Subr belongs to the calling
        // glyph, whereas the two programs used by seac have private metrics.
        bool Run(ReadOnlySpan<byte> bytes, int depth, bool component = false)
        {
            if (depth > 16) throw new InvalidDataException("Type 1 recursion.");
            for (int pos = 0; pos < bytes.Length;)
            {
                if (++operations > 32768 || Path.Length > 262144) throw new InvalidDataException("Type 1 glyph size.");
                int op = bytes[pos++];
                if (op >= 32)
                {
                    if (op == 255) { args[top++] = BinaryPrimitives.ReadInt32BigEndian(bytes[pos..]); pos += 4; }
                    else args[top++] = op switch
                    {
                        <= 246 => op - 139,
                        <= 250 => (op - 247) * 256 + bytes[pos++] + 108,
                        _ => -(op - 251) * 256 - bytes[pos++] - 108
                    };
                    continue;
                }
                if (op == 12) op = 1200 + bytes[pos++];
                int required = op switch
                {
                    4 or 6 or 7 or 10 or 22 => 1,
                    1 or 3 or 5 or 13 or 21 or 1212 or 1216 or 1233 => 2,
                    30 or 31 or 1207 => 4,
                    1206 => 5, 8 or 1201 or 1202 => 6, _ => 0
                };
                if (top < required) throw new InvalidDataException("Type 1 argument stack.");
                switch (op)
                {
                    case 1 or 3 or 1200 or 1201 or 1202: break; // stem and alignment hints
                    case 4: Move(0, args[0]); break;
                    case 5: Line(args[0], args[1]); break;
                    case 6: Line(args[0], 0); break;
                    case 7: Line(0, args[0]); break;
                    case 8: Curve(args[0], args[1], args[2], args[3], args[4], args[5]); break;
                    case 9:
                        if (open) Path.Append('Z');
                        open = false; // closepath does not change the Type 1 current point
                        break;
                    case 10:
                        if (!font.subroutines.TryGetValue((int)args[--top], out var sub))
                            throw new InvalidDataException("Missing Type 1 subroutine.");
                        if (Run(sub, depth + 1, component)) return true;
                        continue;
                    case 11: return false;
                    case 14: return true;
                    case 13 or 1207:
                        x = offsetX + args[0]; y = offsetY + (op == 13 ? 0 : args[1]);
                        if (!component)
                        {
                            var m = font.matrix;
                            Width = 1000 * (op == 13 ? args[1] * m[0] : args[2] * m[0] + args[3] * m[2]);
                            if (!double.IsFinite(Width) || Math.Abs(Width) > 1e8)
                                throw new InvalidDataException("Type 1 advance.");
                            metrics = true;
                        }
                        break;
                    case 21: Move(args[0], args[1]); break;
                    case 22: Move(args[0], 0); break;
                    case 30: Curve(0, args[0], args[1], args[2], args[3], 0); break;
                    case 31: Curve(args[0], 0, args[1], args[2], 0, args[3]); break;
                    case 1206: // seac: use StandardEncoding even when the font has been re-encoded
                        int accent = (int)args[4];
                        double dx = x + args[1] - args[0], dy = offsetY + args[2];
                        Component((int)args[3], offsetX, offsetY, depth);
                        Component(accent, dx, dy, depth);
                        return true;
                    case 1212:
                        args[top - 2] /= args[top - 1];
                        if (!double.IsFinite(args[top - 2])) throw new InvalidDataException("Type 1 div.");
                        top--; continue;
                    case 1216: OtherSubr(); continue;
                    case 1217:
                        if (!results.TryPop(out double result)) throw new InvalidDataException("Type 1 pop.");
                        args[top++] = result;
                        continue;
                    case 1233: x = offsetX + args[0]; y = offsetY + args[1]; break;
                    default: throw new InvalidDataException("Type 1 command.");
                }
                top = 0;
            }
            throw new InvalidDataException("Unterminated Type 1 CharString.");
        }
    }
}
