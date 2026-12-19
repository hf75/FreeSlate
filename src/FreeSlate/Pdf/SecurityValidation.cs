namespace FreeSlate.Pdf;

sealed partial class Security
{
    // RF and EF must identify the same filter. An omitted Crypt stage
    // selects the effective EFF (or its StmF fallback), even if authorization
    // is deferred. Do not compare ciphertext, method or recipient identity.
    internal string FileFilter(Dict stream)
    {
        if (stream.ExplicitCryptFilter!=null) return stream.ExplicitCryptFilter;
        string standard=file.Name(encryption.Get("StmF"), "Identity");
        return file.Name(stream.Get("Type"))=="EmbeddedFile"
            ? file.Name(encryption.Get("EFF"),standard) : standard;
    }

    // ISO 32000-1/-2 Tables 20, 23–27. Run after resolving the catalog: the
    // effective edition changes both the public-key permission word and
    // the required crypt-filter lengths. Keep tolerant reading separate.
    internal void CheckCryptFilters()
    {
        void Error(string code, string message) => file.Violation("7.6", code, message);
        bool modern = file.Version == "2.0";
        var d = encryption;
        int version = (int)file.Num(d.Get("V"));
        if (modern && !file.IsInteger(file.Resolve(d.Get("V"))))
            Error("EncryptionVersion", "PDF 2.0 requires an integer /V in the encryption dictionary.");
        if (modern && !publicKey)
        {
            var revision=file.Resolve(d.Get("R"));
            if (!file.IsInteger(revision))
                Error("EncryptionRevision", "PDF 2.0 requires an integer security handler revision.");
            // R=5 was a proprietary implementation. Read existing content
            // under its own algorithm but do not validate it as R=6.
            if (revision is 5d)
                Error("ProprietaryEncryptionRevision", "PDF 2.0 prohibits Standard security handler revision 5.");
        }
        if (file.Resolve(d.Get("Length")) is { } bits &&
            (bits is not double n || !file.IsInteger(bits) || n % 8 != 0 || version switch
            {
                1 => n != 40,
                2 => n is < 40 or > 128,
                4 => n != 128,
                5 or 6 => n != 256,
                _ => false
            }))
            Error("EncryptionKeyLength", "The encryption dictionary /Length is a key length in bits.");
        // The effective edition may have been promoted in the catalog.
        // Tables 22 and 24 retain bit 10 for earlier readers. This is a
        // writer check only. Never withhold assistive access in PDF 2.0.
        if (modern && Permissions is int permissions)
        {
            CheckWord(permissions);
            if (publicKey && EffectiveWord(strings.RawGrant) is int other && other != permissions)
                CheckWord(other);
        }
        void CheckWord(int permissions)
        {
            int reserved = version >= 5 ? unchecked((int)0xffffe000) : unchecked((int)0xfffff000);
            if (publicKey && (permissions & reserved) != reserved)
                Error("RecipientPermissions", "Reserved permission bits must be set on PDF 2.0 public-key recipients.");
            if ((permissions & 0x200) == 0)
                Error(publicKey ? "RecipientPermissions" : "EncryptionPermissions",
                    "PDF 2.0 writers must set permission bit 10 for compatibility with earlier readers.");
        }
        if (publicKey)
        {
            if (!modern && !file.IntegerValue(file.Resolve(d.Get("P")),int.MinValue))
                file.Violation("7.6.4.2","RecipientPermissionEntry",
                    "Expected the signed integer /P for a PDF 1.7 public-key encryption dictionary.");
            if (version >= 4 && file.Resolve(d.Get("Recipients")) != null)
                Error("RecipientLocation", "Use /Recipients on the crypt filter for /adbe.pkcs7.s5.");
        }

        var filters = file.Dictionary(d.Get("CF"));
        if (version < 4)
        {
            if (filters != null || d.Get("StmF") != null || d.Get("StrF") != null || d.Get("EFF") != null)
                Error("CryptFilterVersion", "Crypt filters require /V 4, 5 or 6.");
            return;
        }
        if (version == 6)
        {
            file.ExtensionOperation(32003);
            if (!PdfDocument.DeclaredExtensions(file).Any(e => e.ExtensionLevel == 32003 && e.MatchesKnownDeclaration == true))
                Error("GcmExtension", "AES-GCM requires the ISO/TS 32003:2023 PDF 2.0 developer extension.");
            if (filters == null || !filters.Any(p => p.Key!="Identity" && file.Name(file.Dictionary(p.Value)?.Get("CFM")) == "AESV4"))
                Error("GcmFilter", "Encryption version 6 requires at least one AESV4 crypt filter.");
        }
        if (filters == null) return;
        string stream = file.Name(d.Get("StmF"), "Identity"), str = file.Name(d.Get("StrF"), "Identity");
        string embedded = file.Name(d.Get("EFF"), stream);
        foreach (var (name, value) in filters)
        {
            // Table 20: Identity always has its predefined meaning.
            if (name == "Identity" || value==null) continue;
            if (file.Dictionary(value) is not { Stream: null } filter)
            {
                Error("CryptFilterDictionary", $"Expected a dictionary for /{name}.");
                continue;
            }
            file.CheckCryptNames(filter,true);
            if (file.Resolve(filter.Get("Type")) is not (null or "CryptFilter"))
                Error("CryptFilterType", "Expected /Type /CryptFilter.");
            bool document = name == stream || name == str;
            if (!publicKey && name != "StdCF")
                Error("StandardCryptFilter", "The standard security handler uses /StdCF.");
            if (publicKey && (document && name != "DefaultCryptFilter" ||
                !document && name == embedded && stream == "Identity" && str == "Identity" && name != "DefEmbeddedFile"))
                Error("RecipientCryptFilter", "Expected /DefaultCryptFilter for document data or /DefEmbeddedFile for attachments only.");
            var method = file.Name(filter.Get("CFM"), "None");
            if (version == 4 ? method is not ("V2" or "AESV2") : method != "AESV3" && !(version == 6 && method == "AESV4"))
                Error("EncryptionMethod", "The crypt filter method is inconsistent with /V.");
            var length = file.Resolve(filter.Get("Length"));
            double keyBits = length is double size ? size * (publicKey ? 1 : 8) : 0;
            bool validLength = method switch
            {
                "AESV2" => keyBits == 128,
                "AESV3" or "AESV4" => keyBits == 256,
                "V2" => keyBits is >= 40 and <= 128 && keyBits % 8 == 0,
                _ => length is double
            };
            if ((modern || length != null) && (!file.IsInteger(length) || !validLength))
                Error("CryptFilterLength", publicKey ? "Public-key crypt filter lengths use bits." :
                    "Standard crypt filter lengths use bytes.");
            var auth = file.Resolve(filter.Get("AuthEvent"));
            if (auth is not (null or "DocOpen" or "EFOpen") || !publicKey && auth is "EFOpen")
                Error("CryptAuthEvent", "Expected an authorization event permitted by the security handler.");
            if (!publicKey) continue;
            if (file.Resolve(filter.Get("EncryptMetadata")) is not (null or bool))
                Error("EncryptionMetadata", "Expected a Boolean crypt-filter /EncryptMetadata value.");
            var recipients = file.Resolve(filter.Get("Recipients"));
            if (recipients is object?[] items)
            {
                if (items.Length == 0 || items.Any(item => item is not byte[] { Length: > 0 }))
                    Error("RecipientList", "Expected a nonempty array of direct recipient byte strings.");
            }
            else if (document || recipients is not byte[] { Length: > 0 })
                Error("RecipientList", "Document crypt filters require an array of recipient byte strings.");
        }
    }
}
