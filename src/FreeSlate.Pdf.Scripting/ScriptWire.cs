using System.Buffers.Binary;
using System.Text;
using System.Text.Json;

namespace FreeSlate.Pdf.Scripting;

internal static class ScriptWire
{
    internal const int ProgramLimit = 64 * 1024, InputLimit = 512 * 1024, OutputLimit = 64 * 1024;
    internal const int Calls = 512;
    internal const int Version = 1;
    internal static readonly UTF8Encoding Utf8 = new(false, true);

    internal static byte[] Serialize<T>(T message, int max)
    {
        byte[] bytes = JsonSerializer.SerializeToUtf8Bytes(message);
        CheckSize(bytes.Length, max);
        return bytes;
    }

    static void CheckSize(int length, int max)
    {
        if (length <= 0 || length > max) throw new InvalidDataException("PDF script message size limit.");
    }

    internal static void Send(Stream pipe, byte[] bytes)
    {
        Span<byte> size = stackalloc byte[sizeof(int)];
        BinaryPrimitives.WriteInt32LittleEndian(size, bytes.Length);
        pipe.Write(size);
        pipe.Write(bytes);
        pipe.Flush();
    }

    internal static JsonDocument Receive(Stream pipe, int max)
    {
        Span<byte> size = stackalloc byte[sizeof(int)];
        pipe.ReadExactly(size);
        int length = BinaryPrimitives.ReadInt32LittleEndian(size);
        CheckSize(length, max);
        var bytes = new byte[length];
        pipe.ReadExactly(bytes);
        return JsonDocument.Parse(bytes, new JsonDocumentOptions { MaxDepth = 12, AllowDuplicateProperties = false });
    }
}
