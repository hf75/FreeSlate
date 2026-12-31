using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Text;

namespace FreeSlate.Ocr;

/// <summary>A network as an ONNX file has it: its steps in order, and the numbers that it has learned. Such a file is a message in the
/// format of Protocol Buffers.</summary>
sealed class OnnxFile
{
    internal sealed record Step(string Kind,string[] Inputs,string[] Outputs,Dictionary<string,object> Settings);

    internal List<Step> Steps { get; } = [];
    internal Dictionary<string,Tensor> Learned { get; } = new(StringComparer.Ordinal);
    internal string Input { get; } = "";
    internal string Output { get; } = "";
    /// <summary>Which version of the operators the network means.</summary>
    internal long Version { get; } = 1;

    const int Graph = 7, Operators = 8;

    internal OnnxFile(ReadOnlySpan<byte> data)
    {
        ReadOnlySpan<byte> graph = default;
        for (var file = new Message(data); file.Next();)
        {
            if (file.Field == Graph) graph = file.Bytes;
            if (file.Field != Operators) continue;
            string domain = "";
            long version = 0;
            for (var set = new Message(file.Bytes); set.Next();)
                if (set.Field == 1) domain = set.Text;
                else if (set.Field == 2) version = set.Number;
            if (domain is "" or "ai.onnx") Version = version;
        }
        if (graph.IsEmpty) throw new InvalidDataException("This is no ONNX file.");
        var inputs = new List<string>();
        for (var part = new Message(graph); part.Next();)
            switch (part.Field)
            {
                case 1: Steps.Add(ReadStep(part.Bytes)); break;
                case 5:
                    var (name,tensor) = ReadTensor(part.Bytes);
                    Learned[name] = tensor;
                    break;
                case 11: inputs.Add(Named(part.Bytes)); break;
                case 12 when Output == "": Output = Named(part.Bytes); break;
            }
        // What the network has learned can be named among its inputs as well.
        Input = inputs.Find(i => !Learned.ContainsKey(i)) ?? throw new InvalidDataException("The network has no input.");
        if (Output == "") throw new InvalidDataException("The network has no output.");
    }

    static string Named(ReadOnlySpan<byte> data)
    {
        for (var value = new Message(data); value.Next();)
            if (value.Field == 1) return value.Text;
        return "";
    }

    static Step ReadStep(ReadOnlySpan<byte> data)
    {
        List<string> inputs = [], outputs = [];
        string kind = "";
        var settings = new Dictionary<string,object>(StringComparer.Ordinal);
        for (var step = new Message(data); step.Next();)
            switch (step.Field)
            {
                case 1: inputs.Add(step.Text); break;
                case 2: outputs.Add(step.Text); break;
                case 4: kind = step.Text; break;
                case 5:
                    string name = "";
                    object? value = null;
                    var several = new List<long>();
                    for (var setting = new Message(step.Bytes); setting.Next();)
                        switch (setting.Field)
                        {
                            case 1: name = setting.Text; break;
                            case 2: value = BitConverter.Int32BitsToSingle((int)setting.Number); break;
                            case 3: value = setting.Number; break;
                            case 4: value = setting.Text; break;
                            case 5: value = ReadTensor(setting.Bytes).Value; break;
                            case 8: setting.Whole(several); break;
                        }
                    settings[name] = value ?? several.ToArray();
                    break;
            }
        return new(kind,[.. inputs],[.. outputs],settings);
    }

    static (string Name,Tensor Value) ReadTensor(ReadOnlySpan<byte> data)
    {
        List<long> shape = [], whole = [];
        var numbers = new List<float>();
        ReadOnlySpan<byte> raw = default;
        string name = "";
        long kind = 0;
        for (var tensor = new Message(data); tensor.Next();)
            switch (tensor.Field)
            {
                case 1: tensor.Whole(shape); break;
                case 2: kind = tensor.Number; break;
                case 4:
                    if (!tensor.Long) numbers.Add(BitConverter.Int32BitsToSingle((int)tensor.Number));
                    else foreach (float value in Floats(tensor.Bytes)) numbers.Add(value);
                    break;
                case 5 or 7: tensor.Whole(whole); break;
                case 8: name = tensor.Text; break;
                case 9: raw = tensor.Bytes; break;
            }
        var sides = shape.Select(s => checked((int)s)).ToArray();
        switch (kind)
        {
            case 1: return (name,new(sides,raw.IsEmpty ? [.. numbers] : Floats(raw)));
            case 10:
                var halves = new float[raw.Length/2];
                for (int i = 0; i < halves.Length; i++) halves[i] = (float)BinaryPrimitives.ReadHalfLittleEndian(raw[(2*i)..]);
                return (name,new(sides,halves));
            case 6 or 7:
                if (!raw.IsEmpty)
                    for (int i = 0, size = kind == 7 ? 8 : 4; i < raw.Length; i += size)
                        whole.Add(size == 8 ? BinaryPrimitives.ReadInt64LittleEndian(raw[i..]) : BinaryPrimitives.ReadInt32LittleEndian(raw[i..]));
                return (name,new(sides,[.. whole]));
            default: throw new NotSupportedException($"The network has numbers of a kind that is not supported: {kind}.");
        }
    }

    static float[] Floats(ReadOnlySpan<byte> raw)
    {
        if (BitConverter.IsLittleEndian) return MemoryMarshal.Cast<byte,float>(raw[..(raw.Length/4*4)]).ToArray();
        var values = new float[raw.Length/4];
        for (int i = 0; i < values.Length; i++) values[i] = BinaryPrimitives.ReadSingleLittleEndian(raw[(4*i)..]);
        return values;
    }

    // The fields of a message, one after the other: a key, and then a number or some bytes.
    ref struct Message(ReadOnlySpan<byte> data)
    {
        ReadOnlySpan<byte> rest = data;

        internal int Field { get; private set; }
        internal long Number { get; private set; }
        internal bool Long { get; private set; }
        internal ReadOnlySpan<byte> Bytes { get; private set; }
        internal readonly string Text => Encoding.UTF8.GetString(Bytes);

        internal bool Next()
        {
            if (rest.IsEmpty) return false;
            ulong key = Read(ref rest);
            Field = (int)(key >> 3);
            Number = 0;
            Bytes = default;
            Long = (key & 7) == 2;
            switch (key & 7)
            {
                case 0: Number = (long)Read(ref rest); break;
                case 1:
                    Number = BinaryPrimitives.ReadInt64LittleEndian(Take(8));
                    break;
                case 2:
                    ulong length = Read(ref rest);
                    if (length > (ulong)rest.Length) throw Damaged();
                    Bytes = Take((int)length);
                    break;
                case 5: Number = BinaryPrimitives.ReadInt32LittleEndian(Take(4)); break;
                default: throw Damaged();
            }
            return true;
        }

        /// <summary>Whole numbers, each in a field of its own or all of them in one.</summary>
        internal readonly void Whole(List<long> numbers)
        {
            if (!Long) numbers.Add(Number);
            else for (var several = Bytes; !several.IsEmpty;) numbers.Add((long)Read(ref several));
        }

        ReadOnlySpan<byte> Take(int length)
        {
            if (length > rest.Length) throw Damaged();
            var taken = rest[..length];
            rest = rest[length..];
            return taken;
        }

        static ulong Read(ref ReadOnlySpan<byte> data)
        {
            ulong value = 0;
            for (int i = 0; i < data.Length && i < 10; i++)
            {
                value |= (ulong)(data[i] & 127) << 7*i;
                if (data[i] >= 128) continue;
                data = data[(i+1)..];
                return value;
            }
            throw Damaged();
        }

        static InvalidDataException Damaged() => new("The ONNX file is damaged.");
    }
}
