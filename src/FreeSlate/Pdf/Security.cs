using System.Buffers.Binary;
using System.Security.Cryptography;

namespace FreeSlate.Pdf;

/// <summary>ISO 32000-1/2, 7.6. Standard security handler. Only decrypt on a supplied user or owner password.</summary>
sealed partial class Security
{
    static readonly byte[] Padding = Convert.FromHexString("28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A");
    PdfFile file;
    Dict encryption;
    readonly byte[] key = [];
    readonly record struct Crypt(string Method, byte[]? Key = null, bool Authorized = true,
        RecipientSet? Deferred = null, int? RawGrant = null, string? PrivateName = null);
    readonly Crypt streams, strings, embeddedFiles;
    internal bool SameObjectProtection => streams == strings;
    readonly Dictionary<string, Crypt> methods = new() { ["Identity"] = new("Identity") };
    readonly bool metadata;
    // Public-key permissions use opposite byte orders in ISO 32000-1 §7.6.4.3
    // and corrected ISO 32000-2 §7.6.5.4. The catalog may raise the version
    // only after it has been decrypted. Standard-handler /P never changes.
    readonly int? permissionWord;
    readonly bool publicKey;
    public int? Permissions => EffectiveWord(permissionWord);
    int? EffectiveWord(int? value) => publicKey && file.Version == "2.0" && value is int word
        ? BinaryPrimitives.ReverseEndianness(word) : value;

    public Security(PdfFile file, Dict d, byte[] id, string password)
    {
        this.file = file;
        encryption = d;
        int revision = (int)file.Num(d.Get("R"));
        if (file.Name(d.Get("Filter")) != "Standard")
            throw new NotSupportedException("Unsupported PDF security handler.");
        if (revision is < 2 or > 7)
        {
            file.Violation("7.6","EncryptionRevision","Expected a supported Standard security handler revision.");
            throw new NotSupportedException("Unsupported PDF security handler revision.");
        }
        double p = file.Num(d.Get("P"));
        int permissionBits = p > int.MaxValue ? unchecked((int)(uint)p) : (int)p;
        permissionWord = permissionBits;
        if (file.Validating) CheckStandardDictionary(file, d, revision, permissionBits);
        metadata = revision < 4 || file.Resolve(d.Get("EncryptMetadata")) is not false;
        if (revision >= 4 && file.Dictionary(d.Get("CF")) is { } filters)
        {
            if (filters.Count > 256) throw new InvalidDataException("Too many PDF crypt filters.");
            foreach (var (name, value) in filters)
                if (name != "Identity" && file.Dictionary(value) is { } filter)
                    methods[name] = new(file.Name(filter.Get("CFM"), "None"));
        }
        Crypt Method(string name)
        {
            if (revision < 4) return new("V2");
            return Filter(file.Name(d.Get(name), "Identity"));
        }
        streams = Method("StmF");
        embeddedFiles = file.Resolve(d.Get("EFF"))==null ? streams : Method("EFF");
        strings = Method("StrF");
        byte[] Bytes(string field, int length) => file.Resolve(d.Get(field)) is byte[] b && b.Length >= length ?
            b[..length] : throw new InvalidDataException($"Bad encryption parameter /{field}.");
        byte[] user = Bytes("U", revision >= 5 ? 48 : 32), owner = Bytes("O", revision >= 5 ? 48 : 32);
        if (revision >= 5)
        {
            byte[] pass = PasswordBytes(password, revision);
            bool isOwner;
            using var cipher = Aes.Create();
            try
            {
                isOwner = CryptographicOperations.FixedTimeEquals(
                    PasswordHash(revision,pass,owner.AsSpan(32,8),user),owner.AsSpan(0,32));
                ownerAuthorized = isOwner;
                if (!isOwner && !CryptographicOperations.FixedTimeEquals(
                    PasswordHash(revision,pass,user.AsSpan(32,8),[]),user.AsSpan(0,32))) throw BadPassword();
                var wrapping = isOwner ? PasswordHash(revision,pass,owner.AsSpan(40),user)
                    : PasswordHash(revision,pass,user.AsSpan(40),[]);
                try { cipher.Key = wrapping; }
                finally { CryptographicOperations.ZeroMemory(wrapping); }
            }
            finally { CryptographicOperations.ZeroMemory(pass); }
            key = cipher.DecryptCbc(Bytes(isOwner ? "OE" : "UE", 32), new byte[16], PaddingMode.None);
            cipher.Key = key;
            var perms = cipher.DecryptEcb(Bytes("Perms", 16), PaddingMode.None);
            if (!perms.AsSpan(9, 3).SequenceEqual("adb"u8) || BinaryPrimitives.ReadInt32LittleEndian(perms) != permissionBits ||
                BinaryPrimitives.ReadInt32LittleEndian(perms.AsSpan(4)) != -1 || perms[8] != (metadata ? 'T' : 'F'))
                throw new InvalidDataException("Invalid PDF permissions.");
            return;
        }
        int bits = revision == 2 ? 40 : (int)file.Num(d.Get("Length"), revision == 4 ? 128 : 40);
        if (bits is < 40 or > 128 || bits % 8 != 0) throw new InvalidDataException("Bad PDF key length.");
        int size = bits / 8;
        byte[] padded = LegacyPassword(password);
        bool Matches(byte[] k)
        {
            var check = LegacyUser(revision,k,id);
            return CryptographicOperations.FixedTimeEquals(check,user.AsSpan(0,check.Length));
        }
        try
        {
            key = LegacyKey(revision,size,padded,owner,permissionBits,id,metadata);
            if (Matches(key))
            {
                // Algorithm 3 stores the user password in place of a missing
                // owner password. Whoever knows the only one has all rights.
                ownerAuthorized = password.Length != 0 && OwnerRecovers(LegacyOwner(revision,size,padded,owner,true));
                return;
            }
            CryptographicOperations.ZeroMemory(key);
            var recovered = LegacyOwner(revision,size,padded,owner,true);
            try { key = LegacyKey(revision,size,recovered,owner,permissionBits,id,metadata); }
            finally { CryptographicOperations.ZeroMemory(recovered); }
            if (!Matches(key))
            {
                CryptographicOperations.ZeroMemory(key);
                throw BadPassword();
            }
            ownerAuthorized = true;
        }
        finally { CryptographicOperations.ZeroMemory(padded); }

        bool OwnerRecovers(byte[] recovered)
        {
            try { return CryptographicOperations.FixedTimeEquals(recovered,padded); }
            finally { CryptographicOperations.ZeroMemory(recovered); }
        }
    }

    static PdfPasswordException BadPassword() => new();

    // The same authorization for another state of the document, e.g. after an
    // update or in a complete copy. No password has to be kept for that.
    internal Security For(PdfFile other,Dict? settings = null)
    {
        var copy = (Security)MemberwiseClone();
        copy.file = other;
        if (settings != null) copy.encryption = settings;
        return copy;
    }

    // Tables 20-22 and 25. Check declared fields even when only one credential
    // is supplied, so a malformed unused key is still reported by validation.
    static void CheckStandardDictionary(PdfFile file, Dict d, int revision, int permissions)
    {
        int version = (int)file.Num(d.Get("V"));
        // A 40-bit file can use revision 3 if it needs the more
        // selective controls introduced in that revision (bits 9–12).
        bool selective = (permissions & 0xF00) != 0xF00;
        bool matches = revision switch
        {
            2 => version==1 && !selective,
            3 => version==2 || version==1 && selective,
            4 => version==4,
            5 or 6 => version==5,
            7 => version==6,
            _ => false
        };
        if (!matches || file.Resolve(d.Get("R")) is not double code || code!=revision)
            file.Violation("7.6", "EncryptionRevision", "Inconsistent /R and /V for the Standard security handler.");
        void Length(string name, int expected)
        {
            if (file.Resolve(d.Get(name)) is not byte[] bytes || bytes.Length != expected)
                file.Violation("7.6", "EncryptionEntrySize", $"Expected a {expected}-byte /{name} in the encryption dictionary.");
        }
        Length("O", revision < 5 ? 32 : 48);
        Length("U", revision < 5 ? 32 : 48);
        if (revision >= 5)
        {
            Length("OE", 32);
            Length("UE", 32);
            Length("Perms", 16);
        }
        int reserved = revision == 2 ? unchecked((int)0xFFFFFFC0) : unchecked((int)0xFFFFF0C0);
        if (version >= 5) reserved &= ~0x1000; // ISO/TS 32004 bit 13 is checked with the trailer.
        // Interpret the bits even for a noncanonical positive spelling,
        // but the stored P value must be a signed negative integer.
        if (file.Resolve(d.Get("P")) is not double p || !file.IsInteger(file.Resolve(d.Get("P"))) || p < int.MinValue || p >= 0 ||
            (permissions & 3) != 0 || (permissions & reserved) != reserved)
            file.Violation("7.6", "EncryptionPermissions", "Invalid permissions or reserved bits in /P.");
        if (file.Resolve(d.Get("EncryptMetadata")) is not (null or bool))
            file.Violation("7.6", "EncryptionMetadata", "Expected a Boolean /EncryptMetadata value.");
    }

    Crypt Filter(string name) => methods.TryGetValue(name, out var method) ? method :
        throw new NotSupportedException($"Unknown crypt filter /{name}");

    // Embedded FDF revision 1 is a legacy input format. It uses only the
    // five-byte padded-password digest key, unrelated to the PDF file key.
    internal static byte[] DecryptEmbeddedFdf(byte[] data,string password)
    {
        byte[] padded = LegacyPassword(password);
        byte[] digest = MD5.HashData(padded);
        var legacy = digest[..5];
        try { return Rc4(legacy,data); }
        finally
        {
            CryptographicOperations.ZeroMemory(padded);
            CryptographicOperations.ZeroMemory(digest);
            CryptographicOperations.ZeroMemory(legacy);
        }
    }

    static byte[] Rc4(byte[] key, byte[] bytes, int xor = 0)
    {
        Span<byte> s = stackalloc byte[256];
        for (int i = 0; i < 256; i++) s[i] = (byte)i;
        int j = 0;
        for (int i = 0; i < 256; i++)
        {
            j = (j + s[i] + (key[i % key.Length] ^ xor)) & 255;
            (s[j], s[i]) = (s[i], s[j]);
        }
        j = 0;
        byte[] result = new byte[bytes.Length];
        for (int b = 0; b < bytes.Length; b++)
        {
            int i = (b + 1) & 255;
            j = (j + s[i]) & 255;
            (s[j], s[i]) = (s[i], s[j]);
            result[b] = (byte)(bytes[b] ^ s[(s[i] + s[j]) & 255]);
        }
        return result;
    }

    // 7.5.6 and 7.6. An incremental save uses the existing key, security
    // handler, filter and object generation. It cannot change encryption.
    internal bool NewMetadataClear => !metadata;
    internal byte[] EncryptString(byte[] data, Reference r) => TransformObject(data, strings, r, true);

    internal byte[] EncryptStream(byte[] data, Reference r, string? explicitFilter, bool clearMetadata, bool embedded = false)
    {
        if (clearMetadata) return data;
        var method = explicitFilter == null ? (embedded ? embeddedFiles : streams) : Filter(explicitFilter);
        if (method.Deferred != null)
            throw new UnauthorizedAccessException("Writing an embedded file requires an active recipient grant.");
        return TransformObject(data, method, r, true);
    }

    byte[] Decode(byte[] data, Crypt filter, Reference r) => TransformObject(data, filter, r, false);

    byte[] TransformObject(byte[] data, Crypt filter, Reference r, bool encrypt)
    {
        if (!filter.Authorized) throw new UnauthorizedAccessException("The supplied certificate is not a recipient of this PDF object.");
        string method = filter.Method;
        if (method == "Identity") return data;
        var fileKey = filter.Key ?? key;
        byte[] k = fileKey;
        if (method == "AESV4") return Gcm(data, k, encrypt);
        if (method is "V2" or "AESV2")
        {
            byte[] suffix = method == "AESV2" ? "sAlT"u8.ToArray() : [];
            k = MD5.HashData([.. fileKey, (byte)r.Id, (byte)(r.Id >> 8), (byte)(r.Id >> 16),
                (byte)r.Generation, (byte)(r.Generation >> 8), .. suffix])[..Math.Min(16, fileKey.Length + 5)];
            if (method == "V2") return Rc4(k, data);
        }
        else if (method != "AESV3") throw new NotSupportedException($"PDF crypt filter /{method}");
        using var aes = Aes.Create();
        aes.Key = k;
        if (encrypt)
        {
            var iv = RandomNumberGenerator.GetBytes(16);
            return [.. iv, .. aes.EncryptCbc(data, iv)];
        }
        if (data.Length == 0)
        {
            file.Violation("7.6", "AesPadding", "An AES-CBC value requires an IV and a padded ciphertext block.");
            return [];
        }
        if (data.Length < 32 || data.Length % 16 != 0) throw new InvalidDataException("Invalid AES data length.");
        return aes.DecryptCbc(data.AsSpan(16), data.AsSpan(0, 16));
    }

    public object? Decrypt(object? value, Reference r)
    {
        if (value is byte[] bytes)
        {
            if (strings.PrivateName is string name)
                return PrivateValue(privateEntries![name].Access!,r,bytes,false,false,default);
            return Decode(bytes, strings, r);
        }
        if (value is object?[] items)
            for (int i = 0; i < items.Length; i++) items[i] = Decrypt(items[i], r);
        if (value is Dict d)
        {
            if (d.Get("Type") as string == "XRef") return d;
            foreach (var k in d.Keys.ToArray())
                if (k != "Contents" || d.Get("Type") as string is not ("Sig" or "DocTimeStamp") && !d.ContainsKey("ByteRange"))
                    d[k] = Decrypt(d[k], r);
            if (d.Stream != null)
            {
                // 7.6.1. F replaces the local bytes. Only the embedded
                // stream, if present, has its own encryption context.
                if (file.ExternalData(d)) return d;
                var type = file.Name(d.Get("Type"));
                Dict? options=null;
                Crypt method = type == "EmbeddedFile" ? embeddedFiles : streams;
                var filters = file.Resolve(d.Get("Filter"));
                object?[] list = filters as object?[] ?? (filters == null ? [] : [filters]);
                if (list.Length > 16) throw new InvalidDataException("Excessive filter chain.");
                if (list.Skip(1).Any(item => file.Name(item) == "Crypt"))
                    throw new InvalidDataException("Crypt must be the first and only crypt filter.");
                if (list.Length > 0 && file.Name(list[0]) == "Crypt")
                {
                    var parameters = file.Resolve(d.Get("DecodeParms"));
                    if (parameters is object?[] array) parameters = file.Resolve(array.FirstOrDefault());
                    if (parameters is not (null or Dict)) throw new InvalidDataException("Invalid Crypt parameters.");
                    if (file.Validating && parameters is Dict parametersDictionary &&
                        file.Resolve(parametersDictionary.Get("Type")) is not (null or "CryptFilterDecodeParms"))
                        file.Violation("7.4.10", "CryptParameterType", "Expected /Type /CryptFilterDecodeParms.");
                    var name = file.Resolve((parameters as Dict)?.Get("Name"));
                    if (name is not (null or string)) throw new InvalidDataException("Invalid Crypt name.");
                    if (file.Validating && name is string named && !methods.ContainsKey(named))
                        file.Violation("7.4.10", "CryptFilterName", $"Unknown crypt filter /{named}.");
                    options=parameters as Dict;
                    d.ExplicitCryptFilter = name as string ?? "Identity";
                    method = Filter(d.ExplicitCryptFilter);
                    if (publicKey && file.Validating && method.Method != "Identity" &&
                        file.Resolve(file.Dictionary(file.Dictionary(encryption.Get("CF"))?.Get(d.ExplicitCryptFilter))?.Get("Recipients")) is not byte[])
                        file.Violation("7.6", "StreamRecipientList", "An explicit stream crypt filter requires one seed-only recipient envelope.");
                    d.CryptProcessed = true;
                }
                // EncryptMetadata exempts only the document-level stream.
                // Component packets still use StmF unless explicitly overridden.
                else if (!metadata && type == "Metadata" &&
                    file.Catalog?.Get("Metadata") is Reference documentPacket && documentPacket == r)
                    method = Filter("Identity");
                // Classify the actual filter after any explicit override.
                d.ClearMetadata = type == "Metadata" && method.Method == "Identity";
                d.RawRecipientGrant = method.RawGrant;
                if (method.PrivateName is string privateName)
                    OpenPrivateStream(d,privateName,r,type=="EmbeddedFile",options);
                else if (type == "EmbeddedFile" && method.Deferred is { } recipients)
                {
                    // Retain encrypted bytes privately. Callers must never
                    // receive ciphertext or cache a different reader's grant.
                    byte[] encrypted = d.Stream;
                    d.Stream = [];
                    d.OpenEmbedded = cert =>
                    {
                        if (!cert.HasPrivateKey) throw new UnauthorizedAccessException("A recipient private key is required.");
                        var (grant, _) = Authorize(recipients, cert);
                        try
                        {
                            if (!grant.Authorized || !AllowsExport(grant.RawGrant))
                                throw new UnauthorizedAccessException("The recipient may not extract this embedded file.");
                            // A later EFOpen may legitimately reopen these exact bytes.
                            return grant.Method == "AESV4" ? Gcm(encrypted, grant.Key!, false, original: false)
                                : Decode(encrypted, grant, r);
                        }
                        finally { if (grant.Key != null) CryptographicOperations.ZeroMemory(grant.Key); }
                    };
                }
                else d.Stream = Decode(d.Stream, method, r);
            }
        }
        return value;
    }
}
