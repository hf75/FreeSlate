using System.Text.Json;

namespace FreeSlate.Pdf.Scripting;

public sealed partial class PdfScriptAdapter
{
    /// <summary>Attach explicitly to a 3D session before activation. A shared
    /// model can use the same runtime for its authorized views.</summary>
    public IPdfArtworkRuntime Artwork(Func<PdfArtwork, bool> approve)
    {
        ArgumentNullException.ThrowIfNull(approve);
        return new ArtworkHost(directory, approve);
    }

    sealed class ArtworkHost(string directory, Func<PdfArtwork, bool> approve) : IPdfArtworkRuntime
    {
        PdfArtwork? grant;

        public bool AllowScript(PdfArtwork artwork)
        {
            grant = null;
            if (!artwork.HasScript || !approve(artwork)) return false;
            grant = artwork;
            return true;
        }

        public IPdfArtworkScript Instantiate(PdfArtwork artwork, ReadOnlyMemory<byte> program)
        {
            var allowed = grant;
            grant = null;
            if (allowed == null || !ReferenceEquals(allowed, artwork)) throw new UnauthorizedAccessException();
            return new ArtworkScript(directory, artwork, Decode(program));
        }
    }

    sealed class ArtworkScript : IPdfArtworkScript
    {
        readonly ScriptRealm realm;
        public IReadOnlyList<PdfArtworkNode> Initial { get; }
        public bool Animated { get; }

        internal ArtworkScript(string directory, PdfArtwork artwork, string script)
        {
            realm = new ScriptRealm(directory);
            try
            {
                var response = realm.Call("artwork", new
                {
                    mediaIndex = artwork.MediaIndex, assetIndex = artwork.AssetIndex, view = artwork.InitialView
                }, script);
                Animated = response.GetProperty("animated").GetBoolean();
                Initial = Nodes(response.GetProperty("nodes"));
                if (!Animated) realm.Dispose();
            }
            catch
            {
                realm.Dispose();
                throw;
            }
        }

        public IReadOnlyList<PdfArtworkNode> Frame(double elapsed)
        {
            if (!Animated || !double.IsFinite(elapsed) || elapsed < 0)
                throw new ArgumentOutOfRangeException(nameof(elapsed));
            try { return Nodes(realm.Call("frame", elapsed)); }
            catch
            {
                realm.Dispose();
                throw;
            }
        }

        static IReadOnlyList<PdfArtworkNode> Nodes(JsonElement nodes)
        {
            if (nodes.ValueKind != JsonValueKind.Array || nodes.GetArrayLength() > 256)
                throw new InvalidDataException("Invalid 3D update list.");
            var updates = new List<PdfArtworkNode>();
            foreach (var node in nodes.EnumerateArray())
            {
                string? name = null;
                double? opacity = null;
                bool? visible = null;
                PdfMatrix3? matrix = null;
                foreach (var item in node.EnumerateObject())
                    switch (item.Name)
                    {
                        case "name": name = item.Value.GetString(); break;
                        case "opacity": opacity = item.Value.GetDouble(); break;
                        case "visible": visible = item.Value.GetBoolean(); break;
                        case "matrix": matrix = Matrix(item.Value); break;
                        default: throw new InvalidDataException("Unknown 3D update property.");
                    }
                if (name is not { Length: > 0 and <= 1024 } || name.Contains('\0') ||
                    opacity is double a && (!double.IsFinite(a) || a is < 0 or > 1) ||
                    opacity == null && visible == null && matrix == null)
                    throw new InvalidDataException("Invalid 3D update.");
                updates.Add(new PdfArtworkNode(name, opacity, visible, matrix));
            }
            return updates.AsReadOnly();
        }

        static PdfMatrix3 Matrix(JsonElement matrix)
        {
            if (matrix.ValueKind != JsonValueKind.Array || matrix.GetArrayLength() != 12)
                throw new InvalidDataException("Expected a PDF 3D affine transform.");
            double[] values = matrix.EnumerateArray().Select(v => v.GetDouble()).ToArray();
            if (values.Any(v => !double.IsFinite(v) || Math.Abs(v) > 1e9))
                throw new InvalidDataException("Invalid 3D transform component.");
            PdfPoint3 Row(int i) => new(values[i], values[i + 1], values[i + 2]);
            return new PdfMatrix3(Row(0), Row(3), Row(6), Row(9));
        }

        public void Dispose() => realm.Dispose();
    }
}
