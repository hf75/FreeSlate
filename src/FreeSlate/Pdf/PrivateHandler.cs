namespace FreeSlate
{
    /// <summary>A private crypt filter presented to a trusted caller. Dictionaries
    /// contain reserialized PDF syntax, not live parser objects. References are
    /// preserved as references. All values, including the names, are untrusted.</summary>
    public sealed record PdfPrivateFilter(string Name,string? SubFilter,int Version,string AuthEvent,
        ReadOnlyMemory<byte> DocumentId,ReadOnlyMemory<byte> EncryptionDictionary,
        ReadOnlyMemory<byte> FilterDictionary);

    /// <summary>One protected value, after string unescaping and before stream
    /// decoding. For an explicit Crypt stage, DecodeParameters contains its
    /// parameter dictionary. Treat the input and parameters as untrusted.</summary>
    public sealed record PdfPrivateValue(int ObjectNumber,int Generation,bool IsStream,bool IsEmbeddedFile,
        ReadOnlyMemory<byte> Input,ReadOnlyMemory<byte> DecodeParameters);

    /// <summary>Grant for a private handler. Decrypt returns the plaintext of
    /// one value, or throws on failure. The caller manages its own secrets.</summary>
    public sealed record PdfPrivateAccess(PdfCopyPermissions Permissions,Func<PdfPrivateValue,byte[]> Decrypt);

    /// <summary>Caller-selected provider for the private CFM None method of
    /// ISO 32000-1, 7.6.5 and ISO 32000-2, 7.6.6. Filter must exactly match a
    /// private handler name. Authorize returns null to deny an event. This is
    /// never a fallback for the standard or public-key handlers.</summary>
    public sealed record PdfPrivateSecurityHandler(string Filter,Func<PdfPrivateFilter,PdfPrivateAccess?> Authorize);

    public sealed partial class PdfDocument
    {
        /// <summary>Open a document using an explicitly trusted private handler.
        /// No provider is discovered or installed from a document. The provider
        /// must be usable until the document is disposed. Incremental output
        /// under an application-defined encryption algorithm is unsupported.</summary>
        public static PdfDocument OpenWithSecurityHandler(Stream stream,PdfPrivateSecurityHandler handler)
        {
            ArgumentNullException.ThrowIfNull(stream);
            ArgumentNullException.ThrowIfNull(handler);
            ArgumentNullException.ThrowIfNull(handler.Authorize);
            if (string.IsNullOrEmpty(handler.Filter) || handler.Filter is "Standard" or "Adobe.PubSec")
                throw new ArgumentException("Expected a private security handler name.",nameof(handler));
            var source=ReadSource(stream,null,null,null,handler:handler);
            return new PdfDocument(source).PrepareSignedHistory(null,null);
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Security
    {
        readonly PdfPrivateSecurityHandler? custom;
        internal bool PrivateHandler => custom!=null;
        sealed record PrivateEntry(PdfPrivateFilter Request,PdfPrivateAccess? Access);
        readonly Dictionary<string,PrivateEntry>? privateEntries;

        internal Security(PdfFile file,Dict encryption,PdfPrivateSecurityHandler handler)
        {
            this.file=file;
            this.encryption=encryption;
            custom=handler;
            if (file.Resolve(encryption.Get("V")) is not double version || version is not (4 or 5) ||
                file.Resolve(encryption.Get("CF")) is not Dict { Stream:null, Count: >0 and <=256 } map)
                throw new NotSupportedException("Expected private PDF crypt filters with V 4 or 5.");
            if (file.Resolve(encryption.Get("SubFilter")) is not (null or string { Length:>0 }) ||
                file.Resolve(encryption.Get("EncryptMetadata")) is not (null or bool))
                throw new InvalidDataException("Malformed private security declaration.");
            metadata=file.Resolve(encryption.Get("EncryptMetadata")) is not false;
            string Default(string key,string fallback) => file.Resolve(encryption.Get(key)) switch
            {
                null=>fallback, string { Length:>0 } name=>name,
                _=>throw new InvalidDataException("Invalid private crypt filter reference.")
            };
            string stream=Default("StmF","Identity"),str=Default("StrF","Identity"),embedded=Default("EFF",stream);
            var id=(file.FileId().FirstOrDefault() as byte[])?.ToArray() ?? [];
            var declaration=Describe(encryption);
            privateEntries=[];
            int? permissions=null;
            foreach (var (name,value) in map)
            {
                if (name=="Identity" || value==null) continue;
                if (file.Resolve(value) is not Dict { Stream:null } cf ||
                    file.Resolve(cf.Get("Type")) is not (null or "CryptFilter") ||
                    file.Resolve(cf.Get("AuthEvent")) is not (null or "EFOpen" or "DocOpen"))
                    throw new InvalidDataException("Invalid private crypt filter declaration.");
                if (file.Resolve(cf.Get("CFM")) is not (null or "None"))
                    throw new NotSupportedException("Private decryption requires CFM None.");
                bool deferred=name!=stream && name!=str && file.Name(cf.Get("AuthEvent"))=="EFOpen";
                var request=new PdfPrivateFilter(name,file.Resolve(encryption.Get("SubFilter")) as string,(int)version,
                    deferred ? "EFOpen" : "DocOpen",id,declaration,Describe(cf));
                PdfPrivateAccess? access=null;
                if (!deferred)
                {
                    access=AuthorizePrivate(request);
                    int grant=UserGrant(access.Permissions);
                    permissions=permissions.HasValue ? permissions.Value & grant : grant;
                }
                privateEntries.Add(name,new(request,access));
                methods[name]=new("None",PrivateName:name);
            }
            if (privateEntries.Count==0) throw new InvalidDataException("Missing private crypt filter.");
            streams=Filter(stream);
            strings=Filter(str);
            embeddedFiles=Filter(embedded);
            permissionWord=permissions;
        }

        byte[] Describe(Dict? dict)
        {
            if (dict==null) return [];
            using var output=new MemoryStream();
            new PdfFile.ValueWriter(output).Write(dict);
            if (output.Length>4*1024*1024) throw new InvalidDataException("Private handler dictionary limit.");
            file.Charge((int)output.Length);
            return output.ToArray();
        }

        PdfPrivateAccess AuthorizePrivate(PdfPrivateFilter request)
        {
            var access=custom!.Authorize(request);
            if (access?.Decrypt==null)
                throw new UnauthorizedAccessException("Private crypt filter authorization failed.");
            _=UserGrant(access.Permissions);
            return access;
        }

        byte[] PrivateValue(PdfPrivateAccess grant,Reference id,byte[] encrypted,
            bool stream,bool embedded,ReadOnlyMemory<byte> parameters)
        {
            var data=grant.Decrypt(new(id.Id,id.Generation,stream,embedded,encrypted.ToArray(),parameters));
            if (data==null || data.Length>PdfFile.Limit)
                throw new InvalidDataException("Private security handler returned invalid data.");
            file.Charge(data.Length);
            return data.ToArray();
        }

        void OpenPrivateStream(Dict target,string name,Reference id,bool embedded,Dict? parameters)
        {
            var entry=privateEntries![name];
            var bytes=target.Stream!;
            var settings=Describe(parameters);
            if (entry.Access is { } grant)
            {
                target.Stream=PrivateValue(grant,id,bytes,true,embedded,settings);
                return;
            }
            if (!embedded) throw new UnauthorizedAccessException("EFOpen is restricted to embedded files.");
            target.Stream=[];
            target.OpenPrivateEmbedded=()=>
            {
                var access=AuthorizePrivate(entry.Request);
                if (!access.Permissions.HasFlag(PdfCopyPermissions.Copy))
                    throw new UnauthorizedAccessException("Private handler denied attachment extraction.");
                return PrivateValue(access,id,bytes,true,true,settings);
            };
        }
    }
}
