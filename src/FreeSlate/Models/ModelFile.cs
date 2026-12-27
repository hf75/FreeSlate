using System.Buffers.Binary;
using System.Numerics;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace FreeSlate.Models;

/// <summary>
/// A 3D model file as Office embeds it: glTF 2.0, one binary file (.glb) or JSON with everything in it (.gltf). It gives the
/// model's triangles as they stand at rest or at a moment of one of its animations, with their materials and pictures.
/// </summary>
sealed class ModelFile
{
    /// <summary>What a model's surface is made of (a glTF material, metallic and rough).</summary>
    public sealed record Material(Vector4 Color, float Metallic, float Roughness, Vector3 Emissive, Texture? ColorPicture, Texture? MetalPicture, Texture? NormalPicture, Texture? ShadePicture, Texture? EmissivePicture,
        float NormalScale, float ShadeStrength, bool Unlit, bool TwoSided, char Alpha, float Cutoff)
    {
        public static readonly Material Plain = new(Vector4.One, 1, 1, Vector3.Zero, null, null, null, null, null, 1, 1, false, false, 'O', 0.5f);
    }

    /// <summary>A picture on a surface with how it goes on beyond its edges, and which of the two sets of places it lies by.</summary>
    public sealed record Texture(Raster Picture, int Places, int Across, int Down, bool Crisp);

    /// <summary>A picture's points and its halves, for surfaces far away.</summary>
    public sealed class Raster
    {
        public List<(int Width, int Height, byte[] Rgba)> Levels { get; } = [];

        public Raster(int width, int height, byte[] rgba)
        {
            Levels.Add((width, height, rgba));
            while (Levels[^1] is { Width: > 1 } or { Height: > 1 })
            {
                var (w, h, from) = Levels[^1];
                var (nw, nh) = (Math.Max(1, w / 2), Math.Max(1, h / 2));
                var to = new byte[nw * nh * 4];
                for (var y = 0; y < nh; y++)
                {
                    for (var x = 0; x < nw; x++)
                    {
                        var (x2, y2) = (Math.Min(2 * x + 1, w - 1), Math.Min(2 * y + 1, h - 1));
                        for (var c = 0; c < 4; c++)
                            to[(y * nw + x) * 4 + c] = (byte)((from[(2 * y * w + 2 * x) * 4 + c] + from[(2 * y * w + x2) * 4 + c] + from[(y2 * w + 2 * x) * 4 + c] + from[(y2 * w + x2) * 4 + c] + 2) / 4);
                    }
                }
                Levels.Add((nw, nh, to));
            }
        }
    }

    /// <summary>A piece of the model of one material: three corners a triangle, in the model's own space.</summary>
    public sealed record Part(Vector3[] Points, Vector3[]? Normals, Vector4[]? Tangents, Vector2[]? Places, Vector2[]? MorePlaces, Vector4[]? Colors, int[] Corners, Material Material);

    readonly JsonObject json;
    readonly List<ReadOnlyMemory<byte>> buffers = [];
    readonly Dictionary<int, float[]> numbers = [];
    readonly Dictionary<int, Material> materials = [];
    readonly Dictionary<int, Raster?> pictures = [];
    long budget = 60_000_000;

    ModelFile(JsonObject json) => this.json = json;

    /// <exception cref="InvalidDataException">The bytes are no glTF 2.0 file, or name what is not in them.</exception>
    public static ModelFile Read(byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        try
        {
            ReadOnlyMemory<byte> text = bytes, data = default;
            if (bytes.AsSpan().StartsWith("glTF"u8))
            {
                text = default;
                for (var at = 12; at + 8 <= bytes.Length;)
                {
                    var (length, kind) = (BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(at)), BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(at + 4)));
                    if (at + 8L + length > bytes.Length)
                        throw new InvalidDataException("The model file is cut short.");
                    var chunk = bytes.AsMemory(at + 8, (int)length);
                    if (kind == 0x4E4F534A)
                        text = chunk;
                    else if (kind == 0x004E4942)
                        data = chunk;
                    at += 8 + (int)length;
                }
            }
            if (JsonNode.Parse(text.Span) is not JsonObject json || json["asset"] == null)
                throw new InvalidDataException("The file is no glTF model.");
            var model = new ModelFile(json);
            foreach (var buffer in List(json["buffers"]))
                model.buffers.Add((string?)buffer?["uri"] is { } uri ? uri.StartsWith("data:", StringComparison.Ordinal) ? DataOf(uri) : default(ReadOnlyMemory<byte>) : model.buffers.Count == 0 ? data : default);
            return model;
        }
        catch (Exception e) when (e is JsonException or FormatException or InvalidOperationException or ArgumentException)
        {
            throw new InvalidDataException("The file is no glTF model.", e);
        }
    }

    static byte[] DataOf(string uri) => Convert.FromBase64String(uri[(uri.IndexOf(',') + 1)..]);
    static IEnumerable<JsonNode?> List(JsonNode? node) => node as JsonArray ?? [];
    static JsonNode? At(JsonNode? list, int index) => list is JsonArray array && index >= 0 && index < array.Count ? array[index] : null;
    static int? Whole(JsonNode? node) => node is JsonValue value ? value.TryGetValue(out int i) ? i : value.TryGetValue(out double d) && d is >= int.MinValue and <= int.MaxValue ? (int)d : null : null;
    static float Number(JsonNode? node, float otherwise) => node is JsonValue value && value.TryGetValue(out double d) ? (float)d : otherwise;

    static float[] Numbers(JsonNode? node, params float[] otherwise)
    {
        var list = List(node).Select(n => Number(n, 0)).ToArray();
        return list.Length >= otherwise.Length ? list : otherwise;
    }

    /// <summary>How many animations the model brings.</summary>
    public int Animations => (json["animations"] as JsonArray)?.Count ?? 0;

    /// <summary>What the writer of the file noted beside its name (asset.extras).</summary>
    public JsonNode? Remarks => json["asset"]?["extras"];

    // The numbers an accessor names, one after another; raw ones are not made shares of one.
    float[] Values(int index, bool raw = false)
    {
        if (!raw && numbers.TryGetValue(index, out var known))
            return known;
        var accessor = At(json["accessors"], index) ?? throw new InvalidDataException("The model names numbers it does not have.");
        var (size, count) = (Size((string?)accessor["type"]), Whole(accessor["count"]) ?? 0);
        if (count < 0 || (budget -= (long)count * size) < 0)
            throw new InvalidDataException("The model is larger than one that can be shown.");
        var result = new float[count * size];
        var (type, shares) = (Whole(accessor["componentType"]) ?? 5126, !raw && (bool?)accessor["normalized"] == true);
        if (Whole(accessor["bufferView"]) is { } view)
            Fill(result, view, Whole(accessor["byteOffset"]) ?? 0, type, size, count, shares);
        if (accessor["sparse"] is { } sparse && Whole(sparse["count"]) is > 0 and var changes)
        {
            var (places, values) = (new float[changes], new float[changes * size]);
            Fill(places, Whole(sparse["indices"]?["bufferView"]) ?? -1, Whole(sparse["indices"]?["byteOffset"]) ?? 0, Whole(sparse["indices"]?["componentType"]) ?? 5123, 1, changes, false);
            Fill(values, Whole(sparse["values"]?["bufferView"]) ?? -1, Whole(sparse["values"]?["byteOffset"]) ?? 0, type, size, changes, shares);
            for (var i = 0; i < changes; i++)
            {
                if (places[i] >= 0 && places[i] < count)
                    Array.Copy(values, i * size, result, (int)places[i] * size, size);
            }
        }
        if (!raw)
            numbers[index] = result;
        return result;
    }

    static int Size(string? type) => type switch { "VEC2" => 2, "VEC3" => 3, "VEC4" or "MAT2" => 4, "MAT3" => 9, "MAT4" => 16, _ => 1 };

    ReadOnlyMemory<byte> View(int index, out int stride)
    {
        var view = At(json["bufferViews"], index) ?? throw new InvalidDataException("The model names bytes it does not have.");
        stride = Whole(view["byteStride"]) ?? 0;
        var (buffer, from, length) = (Whole(view["buffer"]) ?? 0, Whole(view["byteOffset"]) ?? 0, Whole(view["byteLength"]) ?? 0);
        if (buffer < 0 || buffer >= buffers.Count || from < 0 || length < 0 || (long)from + length > buffers[buffer].Length)
            throw new InvalidDataException("The model names bytes it does not have.");
        return buffers[buffer].Slice(from, length);
    }

    void Fill(float[] into, int view, int offset, int type, int size, int count, bool shares)
    {
        var bytes = View(view, out var stride).Span;
        var one = type switch { 5120 or 5121 => 1, 5122 or 5123 => 2, _ => 4 };
        if (stride <= 0)
            stride = one * size;
        if (offset < 0 || count > 0 && offset + (long)stride * (count - 1) + one * size > bytes.Length)
            throw new InvalidDataException("The model names bytes it does not have.");
        for (var i = 0; i < count; i++)
        {
            for (var c = 0; c < size; c++)
            {
                var from = bytes[(offset + i * stride + c * one)..];
                into[i * size + c] = type switch
                {
                    5120 => shares ? Math.Max((sbyte)from[0] / 127f, -1) : (sbyte)from[0],
                    5121 => shares ? from[0] / 255f : from[0],
                    5122 => BinaryPrimitives.ReadInt16LittleEndian(from) is var s && shares ? Math.Max(s / 32767f, -1) : s,
                    5123 => BinaryPrimitives.ReadUInt16LittleEndian(from) is var u && shares ? u / 65535f : u,
                    5125 => BinaryPrimitives.ReadUInt32LittleEndian(from),
                    _ => BinaryPrimitives.ReadSingleLittleEndian(from),
                };
            }
        }
    }

    Material MaterialOf(int? index)
    {
        if (index is not { } number || At(json["materials"], number) is not { } said)
            return Material.Plain;
        if (materials.TryGetValue(number, out var known))
            return known;
        var surface = said["pbrMetallicRoughness"];
        var color = Numbers(surface?["baseColorFactor"], 1, 1, 1, 1);
        var glow = Numbers(said["emissiveFactor"], 0, 0, 0);
        // PowerPoint keeps the factors of the color in eight bits.
        static float Eight(float value) => MathF.Round(Math.Clamp(value, 0, 1) * 255) / 255;
        return materials[number] = new(new(Eight(color[0]), Eight(color[1]), Eight(color[2]), Math.Clamp(color[3], 0, 1)), Number(surface?["metallicFactor"], 1), Number(surface?["roughnessFactor"], 1),
            new(glow[0], glow[1], glow[2]), TextureOf(surface?["baseColorTexture"]), TextureOf(surface?["metallicRoughnessTexture"]), TextureOf(said["normalTexture"]), TextureOf(said["occlusionTexture"]),
            TextureOf(said["emissiveTexture"]), Number(said["normalTexture"]?["scale"], 1), Number(said["occlusionTexture"]?["strength"], 1), said["extensions"]?["KHR_materials_unlit"] != null,
            (bool?)said["doubleSided"] == true, (string?)said["alphaMode"] switch { "MASK" => 'M', "BLEND" => 'B', _ => 'O' }, Number(said["alphaCutoff"], 0.5f));
    }

    Texture? TextureOf(JsonNode? said)
    {
        if (said == null || At(json["textures"], Whole(said["index"]) ?? -1) is not { } texture)
            return null;
        var source = Whole(texture["source"]) ?? (texture["extensions"] as JsonObject)?.Select(e => Whole(e.Value?["source"])).FirstOrDefault(s => s != null) ?? -1;
        if (!pictures.TryGetValue(source, out var picture))
            pictures[source] = picture = At(json["images"], source) is { } image ? Picture(image) : null;
        var sampler = At(json["samplers"], Whole(texture["sampler"]) ?? -1);
        return picture == null ? null : new(picture, Whole(said["texCoord"]) ?? 0, Whole(sampler?["wrapS"]) ?? 10497, Whole(sampler?["wrapT"]) ?? 10497, Whole(sampler?["magFilter"]) == 9728);
    }

    Raster? Picture(JsonNode image)
    {
        try
        {
            var bytes = Whole(image["bufferView"]) is { } view ? View(view, out _).ToArray() : (string?)image["uri"] is { } uri && uri.StartsWith("data:", StringComparison.Ordinal) ? DataOf(uri) : [];
            if (Metafiles.Png.Decode(bytes) is var (width, height, rgba))
                return new(width, height, rgba);
            if (Pdf.Dct.Describe(bytes) is not { Width: > 0, Height: > 0 } header)
                return null;
            var samples = Pdf.Dct.Decode(bytes, header.Width, header.Height, -1, out var components, out _);
            var result = new byte[header.Width * header.Height * 4];
            for (var i = 0; i < header.Width * header.Height; i++)
            {
                for (var c = 0; c < 3; c++)
                    result[4 * i + c] = samples[components * i + (components < 3 ? 0 : c)];
                result[4 * i + 3] = 255;
            }
            return new(header.Width, header.Height, result);
        }
        catch (Exception e) when (e is InvalidDataException or NotSupportedException or FormatException)
        {
            // A model without one of its pictures shows its plain colors.
            return null;
        }
    }

    /// <summary>The model's pieces at rest, or at a moment (seconds) of one of its animations.</summary>
    /// <exception cref="InvalidDataException">The file names what it does not have.</exception>
    public List<Part> Parts(int? animation = null, double time = 0)
    {
        budget = 60_000_000;
        var nodes = (json["nodes"] as JsonArray)?.Select(n => new Node(n!)).ToList() ?? [];
        if (animation is { } number && At(json["animations"], number) is { } moving)
            Pose(nodes, moving, time);
        var places = new Matrix4x4?[nodes.Count];
        var roots = At(json["scenes"], Whole(json["scene"]) ?? 0) is { } scene ? List(scene["nodes"]).Select(n => Whole(n) ?? -1) : Enumerable.Range(0, nodes.Count).Except(nodes.SelectMany(n => n.Children));
        var order = new List<int>();
        void Visit(int index, Matrix4x4 around, int depth)
        {
            if (index < 0 || index >= nodes.Count || places[index] != null || depth > 200)
                return;
            order.Add(index);
            var here = nodes[index].Matrix * around;
            places[index] = here;
            foreach (var child in nodes[index].Children)
                Visit(child, here, depth + 1);
        }
        foreach (var root in roots.ToList())
            Visit(root, Matrix4x4.Identity, 0);
        var result = new List<Part>();
        foreach (var index in order)
        {
            var node = nodes[index];
            if (node.Mesh is not { } mesh)
                continue;
            Matrix4x4[]? bones = null;
            if (node.Skin is { } skin && At(json["skins"], skin) is { } said)
            {
                var inverse = Whole(said["inverseBindMatrices"]) is { } matrices ? Values(matrices) : null;
                bones = [.. List(said["joints"]).Select((joint, i) => (inverse != null && inverse.Length >= 16 * (i + 1) ? Node.Read(inverse.AsSpan(16 * i, 16)) : Matrix4x4.Identity)
                    * (Whole(joint) is { } bone && bone >= 0 && bone < places.Length ? places[bone] ?? Matrix4x4.Identity : Matrix4x4.Identity))];
            }
            var weights = node.Weights ?? (At(json["meshes"], mesh)?["weights"] is JsonArray usual ? Numbers(usual) : null);
            foreach (var piece in List(At(json["meshes"], mesh)?["primitives"]))
            {
                if (piece != null && PartOf(piece, bones, places[index]!.Value, weights) is { } part)
                    result.Add(part);
            }
        }
        return result;
    }

    Part? PartOf(JsonNode piece, Matrix4x4[]? bones, Matrix4x4 place, float[]? weights)
    {
        var attributes = piece["attributes"];
        var mode = Whole(piece["mode"]) ?? 4;
        if (mode is not (4 or 5 or 6) || Whole(attributes?["POSITION"]) is not { } position)
            return null;
        float[]? Named(string name) => Whole(attributes?[name]) is { } index ? Values(index) : null;
        var points = Vectors(Values(position));
        var normals = Named("NORMAL") is { } ways && ways.Length == points.Length * 3 ? Vectors(ways) : null;
        foreach (var (target, i) in List(piece["targets"]).Select((t, i) => (t, i)))
        {
            if (weights == null || i >= weights.Length || weights[i] == 0)
                continue;
            if (Whole(target?["POSITION"]) is { } moved)
                Add(points, Values(moved), weights[i]);
            if (normals != null && Whole(target?["NORMAL"]) is { } turned)
                Add(normals, Values(turned), weights[i]);
        }
        var tangents = Named("TANGENT") is { } along && along.Length == points.Length * 4 ? Fours(along) : null;
        if (bones != null && Whole(attributes?["JOINTS_0"]) is { } joints && Named("WEIGHTS_0") is { } shares && Values(joints, raw: true) is var held && held.Length >= 4 * points.Length && shares.Length >= 4 * points.Length)
        {
            for (var i = 0; i < points.Length; i++)
            {
                var sum = default(Matrix4x4);
                for (var c = 0; c < 4; c++)
                {
                    if (shares[4 * i + c] != 0 && held[4 * i + c] < bones.Length)
                        sum += bones[(int)held[4 * i + c]] * shares[4 * i + c];
                }
                Place(i, sum, Turning(sum));
            }
        }
        else
        {
            var turning = Turning(place);
            for (var i = 0; i < points.Length; i++)
                Place(i, place, turning);
        }
        var corners = Whole(piece["indices"]) is { } order ? Array.ConvertAll(Values(order, raw: true), v => (int)v) : Enumerable.Range(0, points.Length).ToArray();
        if (mode != 4)
        {
            // Strips and fans: each corner after the second makes a triangle.
            var single = new List<int>();
            for (var i = 2; i < corners.Length; i++)
                single.AddRange(mode == 6 ? [corners[0], corners[i - 1], corners[i]] : i % 2 == 0 ? [corners[i - 2], corners[i - 1], corners[i]] : [corners[i - 1], corners[i - 2], corners[i]]);
            corners = [.. single];
        }
        if (Array.Exists(corners, c => c < 0 || c >= points.Length))
            throw new InvalidDataException("The model names corners it does not have.");
        // A mirrored piece has its corners the other way round.
        if (bones == null && place.GetDeterminant() < 0)
        {
            for (var i = 0; i + 2 < corners.Length; i += 3)
                (corners[i + 1], corners[i + 2]) = (corners[i + 2], corners[i + 1]);
        }
        Vector2[]? Twos(float[]? values) => values != null && values.Length == points.Length * 2 ? [.. Enumerable.Range(0, points.Length).Select(i => new Vector2(values[2 * i], values[2 * i + 1]))] : null;
        var colors = Named("COLOR_0");
        return new(points, normals, tangents, Twos(Named("TEXCOORD_0")), Twos(Named("TEXCOORD_1")),
            colors?.Length == points.Length * 4 ? Fours(colors) : colors?.Length == points.Length * 3 ? [.. Vectors(colors).Select(c => new Vector4(c, 1))] : null, corners, MaterialOf(Whole(piece["material"])));

        void Place(int i, Matrix4x4 matrix, Matrix4x4 turning)
        {
            points[i] = Vector3.Transform(points[i], matrix);
            if (normals != null)
                normals[i] = Vector3.TransformNormal(normals[i], turning);
            if (tangents != null)
                tangents[i] = new(Vector3.TransformNormal(new(tangents[i].X, tangents[i].Y, tangents[i].Z), matrix), tangents[i].W);
        }
    }

    /// <summary>What turns the directions of surfaces where the matrix places their points.</summary>
    internal static Matrix4x4 Turning(Matrix4x4 matrix)
    {
        matrix.Translation = Vector3.Zero;
        return Matrix4x4.Invert(matrix, out var inverse) ? Matrix4x4.Transpose(inverse) : matrix;
    }

    static Vector3[] Vectors(float[] values) => [.. Enumerable.Range(0, values.Length / 3).Select(i => new Vector3(values[3 * i], values[3 * i + 1], values[3 * i + 2]))];
    static Vector4[] Fours(float[] values) => [.. Enumerable.Range(0, values.Length / 4).Select(i => new Vector4(values[4 * i], values[4 * i + 1], values[4 * i + 2], values[4 * i + 3]))];

    static void Add(Vector3[] to, float[] change, float weight)
    {
        for (var i = 0; i < to.Length && 3 * i + 2 < change.Length; i++)
            to[i] += new Vector3(change[3 * i], change[3 * i + 1], change[3 * i + 2]) * weight;
    }

    /// <summary>A node of the model's tree: where it stands in the one above, moved, turned and scaled.</summary>
    sealed class Node(JsonNode said)
    {
        readonly Matrix4x4? given = said["matrix"] is JsonArray { Count: 16 } matrix ? Read(Numbers(matrix)) : null;

        public Vector3 Move { get; set; } = Three(Numbers(said["translation"], 0, 0, 0));
        public Quaternion Turn { get; set; } = Four(Numbers(said["rotation"], 0, 0, 0, 1));
        public Vector3 Scale { get; set; } = Three(Numbers(said["scale"], 1, 1, 1));
        public float[]? Weights { get; set; } = said["weights"] is JsonArray weights ? Numbers(weights) : null;
        public int? Mesh { get; } = Whole(said["mesh"]);
        public int? Skin { get; } = Whole(said["skin"]);
        public List<int> Children { get; } = [.. List(said["children"]).Select(c => Whole(c) ?? -1)];
        public Matrix4x4 Matrix => given ?? Matrix4x4.CreateScale(Scale) * Matrix4x4.CreateFromQuaternion(Turn) * Matrix4x4.CreateTranslation(Move);

        // A file has a matrix column by column of vectors that stand, which are the rows of one for vectors that lie.
        public static Matrix4x4 Read(ReadOnlySpan<float> m) => new(m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7], m[8], m[9], m[10], m[11], m[12], m[13], m[14], m[15]);
        public static Vector3 Three(float[] v) => new(v[0], v[1], v[2]);
        public static Quaternion Four(float[] v) => new(v[0], v[1], v[2], v[3]);
    }

    /// <summary>How long an animation runs, in seconds.</summary>
    public double Length(int animation) =>
        List(At(json["animations"], animation)?["samplers"]).Select(s => Whole(s?["input"]) is { } input && Values(input) is { Length: > 0 } times ? times[^1] : 0).DefaultIfEmpty(0).Max();

    void Pose(List<Node> nodes, JsonNode animation, double time)
    {
        foreach (var channel in List(animation["channels"]))
        {
            if (Whole(channel?["target"]?["node"]) is not { } index || index < 0 || index >= nodes.Count || At(animation["samplers"], Whole(channel!["sampler"]) ?? -1) is not { } sampler)
                continue;
            var path = (string?)channel["target"]!["path"];
            var (times, values) = (Values(Whole(sampler["input"]) ?? -1), Values(Whole(sampler["output"]) ?? -1));
            if (times.Length == 0)
                continue;
            var value = Sample(times, values, (string?)sampler["interpolation"], path == "rotation", (float)time);
            if (path == "translation" && value.Length >= 3)
                nodes[index].Move = Node.Three(value);
            else if (path == "rotation" && value.Length >= 4)
                nodes[index].Turn = Quaternion.Normalize(Node.Four(value));
            else if (path == "scale" && value.Length >= 3)
                nodes[index].Scale = Node.Three(value);
            else if (path == "weights")
                nodes[index].Weights = value;
        }
    }

    static float[] Sample(float[] times, float[] values, string? way, bool turning, float time)
    {
        var cubic = way == "CUBICSPLINE";
        var size = values.Length / times.Length / (cubic ? 3 : 1);
        // Of a cubic curve each moment has the slope before it, its value and the slope behind it.
        float[] At(int i, int part = 1) => values.AsSpan(cubic ? (3 * i + part) * size : i * size, size).ToArray();
        var next = Array.FindIndex(times, t => t > time);
        if (next == 0 || times.Length == 1)
            return At(0);
        if (next < 0)
            return At(times.Length - 1);
        var (from, span) = (next - 1, times[next] - times[next - 1]);
        var s = span > 0 ? (time - times[from]) / span : 0;
        var (a, b) = (At(from), At(next));
        if (way == "STEP")
            return a;
        if (cubic)
        {
            var (leaving, coming, s2, s3) = (At(from, 2), At(next, 0), s * s, s * s * s);
            return [.. a.Select((v, i) => (2 * s3 - 3 * s2 + 1) * v + span * (s3 - 2 * s2 + s) * leaving[i] + (3 * s2 - 2 * s3) * b[i] + span * (s3 - s2) * coming[i])];
        }
        if (turning && size == 4)
        {
            var q = Quaternion.Slerp(Node.Four(a), Node.Four(b), s);
            return [q.X, q.Y, q.Z, q.W];
        }
        return [.. a.Select((v, i) => v + s * (b[i] - v))];
    }
}
