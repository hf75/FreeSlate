using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate
{
    public enum PdfPathPlatform { Unix, Dos, Mac }

    /// <summary>A simple file specification after PDF string unescaping. Pure byte operations.
    /// No filesystem calls. Components may be untrusted, empty, or contain separator bytes.</summary>
    public sealed partial class PdfFilePath
    {
        readonly byte[][] parts;
        public bool Absolute { get; }
        public int Count => parts.Length;
        public ReadOnlySpan<byte> this[int index] => parts[index];

        PdfFilePath(bool absolute, List<byte[]> components) => (Absolute, parts) = (absolute, components.ToArray());

        public static PdfFilePath Parse(ReadOnlySpan<byte> value)
        {
            if (value.Length > 4 * 1024 * 1024) throw new InvalidDataException("PDF file specification length limit.");
            bool absolute = value is [(byte)'/', ..];
            var components = new List<byte[]>();
            using var component = new MemoryStream();
            for (int i = absolute ? 1 : 0; i < value.Length; i++)
            {
                if (value[i] == '/')
                {
                    if (components.Count >= 65535) throw new InvalidDataException("PDF path component limit.");
                    components.Add(component.ToArray());
                    component.SetLength(0);
                }
                else
                {
                    // Escaped separators are literal bytes, including 5C in a multibyte character.
                    if (value[i] == '\\' && i + 1 < value.Length && value[i + 1] is 47 or 92) i++;
                    component.WriteByte(value[i]);
                }
            }
            components.Add(component.ToArray());
            return new(absolute, components);
        }

        /// <summary>Combine with the file specification of the containing PDF, without opening it.</summary>
        public PdfFilePath ResolveAgainst(PdfFilePath containingFile)
        {
            ArgumentNullException.ThrowIfNull(containingFile);
            if (Absolute) return this;
            if (!containingFile.Absolute) throw new ArgumentException("Expected an absolute base file.", nameof(containingFile));
            var result = new List<byte[]>();
            int size = 0;
            void Append(byte[] item)
            {
                if (item.AsSpan().SequenceEqual(".."u8) && result.Count > 0 && !result[^1].AsSpan().SequenceEqual(".."u8))
                {
                    size -= result[^1].Length;
                    result.RemoveAt(result.Count - 1);
                    return;
                }
                if ((size += item.Length) > 4 * 1024 * 1024 || result.Count >= 65536)
                    throw new InvalidDataException("Resolved PDF path limit.");
                result.Add(item);
            }
            for (int i = 0; i + 1 < containingFile.Count; i++) Append(containingFile.parts[i]);
            foreach (var part in parts) Append(part);
            return new(true, result);
        }

        /// <summary>Historical platform spelling per ISO 32000-1 Table 43. The result is not a trusted local path.</summary>
        public byte[] ToPlatformBytes(PdfPathPlatform platform)
        {
            using var output = new MemoryStream();
            int first = 0;
            byte separator = platform switch
            {
                PdfPathPlatform.Unix => (byte)'/',
                PdfPathPlatform.Dos => (byte)'\\',
                PdfPathPlatform.Mac => (byte)':',
                _ => throw new ArgumentOutOfRangeException(nameof(platform))
            };
            if (Absolute && platform == PdfPathPlatform.Dos)
            {
                if (parts.Length != 0 && parts[0].Length != 0)
                {
                    output.Write(parts[0]);
                    if (parts[0].Length > 1 && parts.Length > 1)
                    {
                        output.WriteByte((byte)'/');
                        output.Write(parts[1]);
                        first++;
                    }
                    output.WriteByte((byte)':');
                }
                first++;
                output.WriteByte(separator);
            }
            else if (Absolute && platform == PdfPathPlatform.Unix) output.WriteByte(separator);
            bool more = false;
            for (int i = first; i < parts.Length; i++)
            {
                if (parts[i].Length == 0 && platform != PdfPathPlatform.Dos) continue;
                if (more) output.WriteByte(separator);
                output.Write(parts[i]);
                more = true;
            }
            return output.ToArray();
        }

        /// <summary>Resolve only a relative path against a containing URL. Encode component
        /// bytes directly. No URL is fetched. An FS /URL value is already a URL, not this syntax.</summary>
        public Uri ResolveAgainst(Uri containingFile)
        {
            string text = ResolveUrlText(containingFile);
            if (!Uri.TryCreate(text, UriKind.Absolute, out var result) ||
                result.Scheme != containingFile.Scheme || result.Authority != containingFile.Authority)
                throw new InvalidDataException("Invalid relative file URL.");
            return result;
        }
    }

    /// <summary>Snapshot of a typed, indirect file specification. Original F bytes are
    /// separate from the decoded Unicode name. All properties are inert metadata.</summary>
    public sealed record PdfFileSpecification(int ObjectNumber, int Generation, string FileSystem,
        byte[]? FileNameBytes, string? UnicodeName, string Description, bool Volatile,
        string? PermanentId, string? ChangingId, IReadOnlyList<string> EmbeddedKeys,
        IReadOnlyList<string> RelatedKeys)
    {
        public IReadOnlyDictionary<string,byte[]> PlatformNames { get; init; } = new Dictionary<string,byte[]>();
        public string Relationship { get; init; } = "";
        /// <summary>The generic path before platform conversion. Prefer UF when
        /// present, represented by UTF-8 bytes here. Named file systems such
        /// as URL have their own syntax and do not supply a generic path.</summary>
        public PdfFilePath? Path => FileSystem.Length != 0 ? null : UnicodeName is { } name ?
            PdfFilePath.Parse(Encoding.UTF8.GetBytes(name)) : LegacyPath;

        /// <summary>The original byte path in F, independent of any Unicode name.</summary>
        public PdfFilePath? LegacyPath => FileSystem.Length == 0 && FileNameBytes != null ?
            PdfFilePath.Parse(FileNameBytes) : null;
    }

    public sealed partial class PdfDocument
    {
        /// <summary>Find indexed file specifications that could refer to the same file before embedding it.
        /// Compares the exact PDF string bytes under the same key and file system. Existing embedded
        /// files are excluded. A name match alone never authorizes linking or replacing a file.</summary>
        public IEnumerable<PdfFileSpecification> FindEmbeddingCandidates(string key,ReadOnlyMemory<byte> name,
            string fileSystem = "",CancellationToken cancellationToken = default)
        {
            CheckExtraction();
            if (key is not ("F" or "UF" or "Unix" or "DOS" or "Mac"))
                throw new ArgumentException("Expected a file specification name key.",nameof(key));
            ArgumentNullException.ThrowIfNull(fileSystem);
            if (name.Length>4*1024*1024) throw new InvalidDataException("PDF file specification length limit.");
            var query=name.ToArray();
            foreach (var spec in file.IndexedFileSpecifications(cancellationToken,key,query,fileSystem))
            {
                ObjectDisposedException.ThrowIf(disposed,this);
                yield return spec;
            }
        }

        /// <summary>7.11.7. Enumerate typed dictionaries in the active index, including
        /// compressed objects. Untyped inline dictionaries and simple strings have no such index.</summary>
        public IEnumerable<PdfFileSpecification> EnumerateFileSpecifications(CancellationToken cancellationToken = default)
        {
            CheckExtraction();
            foreach (var entry in file.IndexedFileSpecifications(cancellationToken))
            {
                ObjectDisposedException.ThrowIf(disposed, this);
                yield return entry;
            }
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal IEnumerable<PdfFileSpecification> IndexedFileSpecifications(CancellationToken token,
            string? key=null,byte[]? name=null,string fileSystem="")
        {
            long budget = Limit, comparisonBudget = Limit;
            foreach (var (id, location) in index)
            {
                token.ThrowIfCancellationRequested();
                if (location.Offset < 0 || Dictionary(new Reference(id, location.Generation)) is not { Stream: null } spec ||
                    Name(spec.Get("Type")) != "Filespec") continue;
                if (key!=null)
                {
                    if (Resolve(spec.Get("EF"))!=null || Resolve(spec.Get("RF"))!=null ||
                        Resolve(spec.Get("EP"))!=null || Resolve(spec.Get(key)) is not byte[] data ||
                        data.Length!=name!.Length) continue;
                    var system=Resolve(spec.Get("FS"));
                    if (system is not (null or string)) continue;
                    string fs=(string?)system ?? "";
                    if (fs.Length!=fileSystem.Length) continue;
                    if ((comparisonBudget-=data.Length+fs.Length)<0)
                        throw new InvalidDataException("PDF file name comparison limit.");
                    if (fs!=fileSystem || !data.AsSpan().SequenceEqual(name)) continue;
                }
                yield return FileSpecification(spec, id, location.Generation, ref budget);
            }
        }

        // File URLs are stored, already escaped ASCII. Verify the actual
        // spelling, without OS path conversion, URL repair or network I/O.
        internal static bool IsFileUrl(byte[] bytes,bool modern=true)
        {
            if (bytes.Length == 0 || !char.IsAsciiLetter((char)bytes[0])) return false;
            int colon = bytes.AsSpan().IndexOf((byte)':');
            if (colon < 1) return false;
            for (int i=1;i<colon;i++)
                if (!char.IsAsciiLetterOrDigit((char)bytes[i]) && bytes[i] is not (43 or 45 or 46)) return false;
            for (int i=colon+1;i<bytes.Length;i++)
            {
                char c = (char)bytes[i];
                if (char.IsAsciiLetterOrDigit(c) || "-._:/?@!$&'()*+,;=".Contains(c)) continue;
                if (c=='%' && i+2<bytes.Length && Lexer.Hex(bytes[i+1])>=0 && Lexer.Hex(bytes[i+2])>=0)
                    i+=2;
                else if (!modern || c is not ('~' or '#' or '[' or ']')) return false;
            }

            var text=Encoding.ASCII.GetString(bytes);
            var scheme=text.AsSpan(0,colon);
            var tail=text.AsSpan(colon+1);
            bool network=scheme.Equals("http",StringComparison.OrdinalIgnoreCase) ||
                scheme.Equals("https",StringComparison.OrdinalIgnoreCase) ||
                scheme.Equals("ftp",StringComparison.OrdinalIgnoreCase);
            if (tail.StartsWith("//",StringComparison.Ordinal))
            {
                tail=tail[2..];
                int end=tail.IndexOfAny('/','?','#');
                var authority=end<0 ? tail : tail[..end];
                tail=end<0 ? [] : tail[end..];
                int at=authority.IndexOf('@');
                if (at>=0)
                {
                    if (authority[..at].ContainsAny('[',']')) return false;
                    authority=authority[(at+1)..];
                    if (authority.Contains('@')) return false;
                }
                if (network && (authority.IsEmpty || authority[0]==':')) return false;
                ReadOnlySpan<char> port=[];
                if (authority.StartsWith("[",StringComparison.Ordinal))
                {
                    int close=authority.IndexOf(']');
                    if (close<2 || !IpLiteral(authority[1..close])) return false;
                    if (++close<authority.Length)
                    {
                        if (authority[close]!=':') return false;
                        port=authority[(close+1)..];
                    }
                }
                else
                {
                    if (authority.ContainsAny('[',']')) return false;
                    int split=authority.IndexOf(':');
                    if (split>=0) port=authority[(split+1)..];
                }
                foreach (char c in port) if (!char.IsAsciiDigit(c)) return false;
            }
            else if (network) return false;
            return !tail.ContainsAny('[',']') && tail.IndexOf('#')==tail.LastIndexOf('#');

            static bool IpLiteral(ReadOnlySpan<char> host)
            {
                if (host.Contains('%')) return false;
                if (host[0] is not ('v' or 'V'))
                    return System.Net.IPAddress.TryParse(host,out var value) &&
                        value.AddressFamily==System.Net.Sockets.AddressFamily.InterNetworkV6;
                int dot=host.IndexOf('.');
                if (dot<2 || dot==host.Length-1) return false;
                foreach (char c in host[1..dot]) if (!char.IsAsciiHexDigit(c)) return false;
                foreach (char c in host[(dot+1)..])
                    if (!char.IsAsciiLetterOrDigit(c) && !"-._~!$&'()*+,;=:".Contains(c)) return false;
                return true;
            }
        }
    }
}
