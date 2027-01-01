using System.Security.Cryptography;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>How a complete new file is written. The defaults keep the
    /// document as it is, including its passwords, and leave out what earlier
    /// revisions and deletions left behind.</summary>
    public sealed class PdfSaveOptions
    {
        /// <summary>Null keeps the protection of the document. <see cref="PdfProtection.None"/>
        /// removes it, anything else replaces it. Both need the owner password, or a
        /// recipient certificate with full control.</summary>
        public PdfProtection? Protection { get; init; }

        /// <summary>Declare a higher version, from 1.4 to 1.7 or 2.0. A copy cannot
        /// declare a lower one than its document.</summary>
        public string? Version { get; init; }

        /// <summary>Pack dictionaries and arrays into compressed object streams, which
        /// needs PDF 1.5. Null does what the source did.</summary>
        public bool? CompressObjects { get; init; }

        /// <summary>Compress streams stored without compression or in an old text
        /// encoding. Nothing is lost by it.</summary>
        public bool CompressStreams { get; init; }

        /// <summary>Store equal fonts, pictures and resources once.</summary>
        public bool MergeDuplicates { get; init; }

        /// <summary>A complete copy has other bytes than its source and would break
        /// every signature. Without this option a signed document is refused. With it
        /// the fields stay and are empty again.</summary>
        public bool DiscardSignatures { get; init; }

        // ISO 19005-2, 6.1.2. An archive is written as PDF 1.7, whatever its document was.
        internal bool Archive { get; init; }

        /// <summary>All that makes a file smaller without changing what it shows.</summary>
        public static PdfSaveOptions Smallest => new()
        {
            CompressObjects = true, CompressStreams = true, MergeDuplicates = true
        };
    }

    /// <summary>The protection of a new file: none, passwords or certificates.
    /// Permissions are honoured by cooperating programs. Only a password that
    /// is needed for opening keeps the content secret.</summary>
    public sealed class PdfProtection
    {
        readonly string? owner, user;
        readonly PdfCopyPermissions permissions;
        readonly IReadOnlyList<PdfRecipientAccess>? recipients;
        readonly bool legacy;

        PdfProtection() { }
        PdfProtection(string owner,string user,PdfCopyPermissions permissions,bool legacy) =>
            (this.owner,this.user,this.permissions,this.legacy) = (owner,user,permissions,legacy);
        PdfProtection(IReadOnlyList<PdfRecipientAccess> recipients) => this.recipients = recipients;

        /// <summary>No protection. Everybody can open and change the file.</summary>
        public static PdfProtection None { get; } = new();

        /// <summary>One password. It opens the file and gives all rights.</summary>
        public static PdfProtection Password(string password,bool aes128 = false)
        {
            if (string.IsNullOrEmpty(password)) throw new ArgumentException("Expected a non-empty password.",nameof(password));
            return new(password,password,PdfCopyPermissions.All,aes128);
        }

        /// <summary>Two passwords. The owner password gives all rights. The other one opens
        /// the file with the permissions stated here. If it is empty, everybody can open it.
        /// The key has 256 bits, or 128 bits for programs from before 2010.</summary>
        public static PdfProtection Passwords(string ownerPassword,string openPassword,
            PdfCopyPermissions permissions,bool aes128 = false)
        {
            if (string.IsNullOrEmpty(ownerPassword)) throw new ArgumentException("Expected a non-empty owner password.",nameof(ownerPassword));
            ArgumentNullException.ThrowIfNull(openPassword);
            if (openPassword == ownerPassword) throw new ArgumentException("User and owner passwords must differ.",nameof(openPassword));
            return new(ownerPassword,openPassword,permissions,aes128);
        }

        /// <summary>Only the holders of these certificates can open the file.</summary>
        public static PdfProtection Recipients(params IReadOnlyList<PdfRecipientAccess> recipients)
        {
            ArgumentNullException.ThrowIfNull(recipients);
            if (recipients.Count == 0) throw new ArgumentException("Expected a recipient.",nameof(recipients));
            return new([..recipients]);
        }

        internal bool Protects => owner != null || recipients != null;

        // ISO 32000-2 describes AES-256 for PDF 2.0. In earlier versions it is
        // the extension with which its authors introduced it, and has to be declared.
        internal bool IsExtension(string version) => owner != null && !legacy && version != "2.0";

        // The lowest version that knows the protection.
        internal string Edition(string version) =>
            string.CompareOrdinal(version,IsExtension(version) ? "1.7" : "1.6") >= 0 ? version : IsExtension(version) ? "1.7" : "1.6";

        internal void Create(PdfFile source,byte[] id,string version,CancellationToken token,Action<Security,Dict> write)
        {
            if (recipients != null) Security.ProtectRecipients(source,recipients,token,write,version);
            else Security.ProtectNew(source,id,user!,owner!,permissions,write,legacy ? "1.7" : "2.0",single:owner == user);
        }
    }
}
