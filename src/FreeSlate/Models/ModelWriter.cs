using System.Buffers.Binary;
using System.Numerics;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace FreeSlate.Models;

/// <summary>Writes a model as one binary glTF 2.0 file, as Office embeds it: its pieces with their corners, directions and colors. Pictures on surfaces are not written.</summary>
static class ModelWriter
{
    /// <param name="remarks">What the reader is to find again beside the model (asset.extras).</param>
    public static byte[] Write(IReadOnlyList<ModelFile.Part> parts, JsonObject? remarks = null)
    {
        using var data = new MemoryStream();
        var (views, accessors, materials, pieces) = (new JsonArray(), new JsonArray(), new JsonArray(), new JsonArray());
        var known = new Dictionary<ModelFile.Material, int>();
        foreach (var part in parts)
        {
            var (low, high) = (part.Points.Aggregate(Vector3.Min), part.Points.Aggregate(Vector3.Max));
            var attributes = new JsonObject { ["POSITION"] = Accessor(part.Points.Length, "VEC3", 5126, 34962, [.. part.Points.SelectMany(p => (float[])[p.X, p.Y, p.Z])], low, high) };
            if (part.Normals != null)
                attributes["NORMAL"] = Accessor(part.Normals.Length, "VEC3", 5126, 34962, [.. part.Normals.SelectMany(p => (float[])[p.X, p.Y, p.Z])]);
            if (part.Colors != null)
                attributes["COLOR_0"] = Accessor(part.Colors.Length, "VEC4", 5126, 34962, [.. part.Colors.SelectMany(p => (float[])[p.X, p.Y, p.Z, p.W])]);
            if (!known.TryGetValue(part.Material, out var material))
            {
                known[part.Material] = material = materials.Count;
                materials.Add((JsonNode)Said(part.Material));
            }
            pieces.Add((JsonNode)new JsonObject { ["attributes"] = attributes, ["indices"] = Accessor(part.Corners.Length, "SCALAR", part.Points.Length < 65535 ? 5123 : 5125, 34963, null, corners: part.Corners), ["material"] = material, ["mode"] = 4 });
        }
        var asset = new JsonObject { ["version"] = "2.0", ["generator"] = "FreeSlate" };
        if (remarks != null)
            asset["extras"] = remarks;
        var json = new JsonObject
        {
            ["asset"] = asset,
            ["scene"] = 0,
            ["scenes"] = new JsonArray(new JsonObject { ["nodes"] = new JsonArray((JsonNode)0) }),
            ["nodes"] = new JsonArray(new JsonObject { ["mesh"] = 0 }),
            ["meshes"] = new JsonArray(new JsonObject { ["primitives"] = pieces }),
            ["materials"] = materials,
            ["accessors"] = accessors,
            ["bufferViews"] = views,
            ["buffers"] = new JsonArray(new JsonObject { ["byteLength"] = data.Length }),
        };
        if (parts.Any(p => p.Material.Unlit))
            json["extensionsUsed"] = new JsonArray((JsonNode)"KHR_materials_unlit");

        using var text = new MemoryStream();
        using (var writer = new Utf8JsonWriter(text, new JsonWriterOptions { Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
            json.WriteTo(writer);
        while (text.Length % 4 != 0)
            text.WriteByte((byte)' ');
        using var file = new MemoryStream();
        file.Write("glTF"u8);
        Number(file, 2);
        Number(file, (uint)(12 + 8 + text.Length + 8 + data.Length));
        Number(file, (uint)text.Length);
        Number(file, 0x4E4F534A);
        text.WriteTo(file);
        Number(file, (uint)data.Length);
        Number(file, 0x004E4942);
        data.WriteTo(file);
        return file.ToArray();

        int Accessor(int count, string type, int kind, int target, float[]? values, Vector3? least = null, Vector3? most = null, int[]? corners = null)
        {
            var from = data.Length;
            Span<byte> four = stackalloc byte[4];
            foreach (var value in values ?? [])
            {
                BinaryPrimitives.WriteSingleLittleEndian(four, value);
                data.Write(four);
            }
            foreach (var corner in corners ?? [])
            {
                BinaryPrimitives.WriteUInt32LittleEndian(four, (uint)corner);
                data.Write(kind == 5123 ? four[..2] : four);
            }
            var length = data.Length - from;
            while (data.Length % 4 != 0)
                data.WriteByte(0);
            views.Add((JsonNode)new JsonObject { ["buffer"] = 0, ["byteOffset"] = from, ["byteLength"] = length, ["target"] = target });
            var accessor = new JsonObject { ["bufferView"] = views.Count - 1, ["componentType"] = kind, ["count"] = count, ["type"] = type };
            if (least is { } a && most is { } b)
                (accessor["min"], accessor["max"]) = (Array(a.X, a.Y, a.Z), Array(b.X, b.Y, b.Z));
            accessors.Add((JsonNode)accessor);
            return accessors.Count - 1;
        }
    }

    static JsonArray Array(params ReadOnlySpan<float> values)
    {
        var result = new JsonArray();
        foreach (var value in values)
            result.Add((JsonNode)value);
        return result;
    }

    static void Number(Stream to, uint value)
    {
        Span<byte> four = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(four, value);
        to.Write(four);
    }

    static JsonObject Said(ModelFile.Material material)
    {
        var said = new JsonObject
        {
            ["pbrMetallicRoughness"] = new JsonObject
            {
                ["baseColorFactor"] = Array(material.Color.X, material.Color.Y, material.Color.Z, material.Color.W),
                ["metallicFactor"] = material.Metallic,
                ["roughnessFactor"] = material.Roughness,
            },
            ["doubleSided"] = material.TwoSided,
        };
        if (material.Emissive != Vector3.Zero)
            said["emissiveFactor"] = Array(material.Emissive.X, material.Emissive.Y, material.Emissive.Z);
        if (material.Alpha is 'B' or 'M')
            said["alphaMode"] = material.Alpha == 'B' ? "BLEND" : "MASK";
        if (material.Unlit)
            said["extensions"] = new JsonObject { ["KHR_materials_unlit"] = new JsonObject() };
        return said;
    }
}
