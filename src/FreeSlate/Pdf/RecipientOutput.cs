using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate
{
    /// <summary>A caller-approved encryption certificate and a recipient's user grants.
    /// FullControl additionally permits changing the protection and requires All.
    /// Certificate selection and trust verification belong to the caller.
    /// The public key alone suffices. Ownership of the certificate stays with the caller.</summary>
    public sealed record PdfRecipientAccess(X509Certificate2 Certificate, PdfCopyPermissions Permissions,
        bool FullControl = false);
}

namespace FreeSlate.Pdf
{
    sealed partial class Security
    {
        // Tables 23, 24 and 27. One CMS content key for each distinct
        // grant. The common seed and ordered envelopes bind the file key.
        internal static void ProtectRecipients(PdfFile source,IReadOnlyList<PdfRecipientAccess> recipients,
            CancellationToken token,Action<Security,Dict> write,string? edition = null)
        {
            ArgumentNullException.ThrowIfNull(recipients);
            int count=recipients.Count;
            if (count is <=0 or >1024) throw new ArgumentOutOfRangeException(nameof(recipients));
            var groups=new Dictionary<int,List<X509Certificate2>>();
            var ids=new HashSet<(string Issuer,string Serial)>();
            var keys=new HashSet<string>();
            int common=-1;
            for (int i=0;i<count;i++)
            {
                token.ThrowIfCancellationRequested();
                if (recipients[i] is not { Certificate:{ } certificate } grant ||
                    grant.FullControl && grant.Permissions!=PdfCopyPermissions.All)
                    throw new ArgumentException("Expected a recipient and consistent permissions.",nameof(recipients));
                int word=UserGrant(grant.Permissions) | (grant.FullControl ? 2 : 0);
                common &= word;
                var serial=certificate.SerialNumberBytes.Span.TrimStart((byte)0);
                if (serial.IsEmpty || certificate.RawDataMemory.Length>1_048_576)
                    throw new ArgumentException("Invalid recipient certificate.",nameof(recipients));
                string issuer=Convert.ToHexString(SHA256.HashData(certificate.IssuerName.RawData));
                string key=Convert.ToHexString(SHA256.HashData(certificate.PublicKey.ExportSubjectPublicKeyInfo()));
                if (!ids.Add((issuer,Convert.ToHexString(serial))) || !keys.Add(key))
                    throw new ArgumentException("Duplicate recipient identity or public key.",nameof(recipients));
                if (!groups.TryGetValue(word,out var members)) groups[word]=members=[];
                members.Add(certificate);
            }
            if (groups.Count>256) throw new InvalidDataException("Recipient group limit.");
            bool modern=(edition ?? source.Version)=="2.0";
            int version=modern ? 5 : 4;
            int bits=modern ? 256 : 128;
            string method=modern ? "AESV3" : "AESV2";
            var envelopes=new List<byte[]>(groups.Count);
            byte[] seed=RandomNumberGenerator.GetBytes(20);
            byte[] secret=[];
            int budget=16_777_216;
            Span<byte> message=stackalloc byte[24];
            try
            {
                seed.CopyTo(message);
                foreach (var (word,members) in groups)
                {
                    if (modern) BinaryPrimitives.WriteInt32BigEndian(message[20..],word);
                    else BinaryPrimitives.WriteInt32LittleEndian(message[20..],word);
                    var content=RecipientEnvelope(members,message,token);
                    if ((budget-=content.Length)<0) throw new InvalidDataException("Recipient byte limit.");
                    envelopes.Add(content);
                }
                secret=RecipientFileKey(seed,envelopes,version,bits,false);
                var filter=new Dict
                {
                    ["Type"]="CryptFilter", ["CFM"]=method, ["AuthEvent"]="DocOpen",
                    ["Length"]=bits, ["EncryptMetadata"]=true,
                    ["Recipients"]=envelopes.Cast<object?>().ToArray()
                };
                var settings=new Dict
                {
                    ["Filter"]="Adobe.PubSec", ["SubFilter"]="adbe.pkcs7.s5", ["V"]=version,
                    ["StmF"]="DefaultCryptFilter", ["StrF"]="DefaultCryptFilter",
                    ["CF"]=new Dict { ["DefaultCryptFilter"]=filter }
                };
                // The first edition also requires a single P value. Only
                // common operations are safe in this compatibility field.
                // The actual grants are the ones inside the CMS envelopes.
                if (!modern) settings["P"]=common;
                write(new Security(source,settings,new(method),secret),settings);
            }
            finally
            {
                CryptographicOperations.ZeroMemory(message);
                CryptographicOperations.ZeroMemory(seed);
                CryptographicOperations.ZeroMemory(secret);
            }
        }
    }
}
