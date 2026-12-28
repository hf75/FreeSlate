using System.Buffers.Binary;
using System.Text;
using System.Security.Cryptography;

namespace FreeSlate
{
    /// <summary>User permissions for a new static copy. They are enforced by
    /// cooperating readers. The owner has all permissions. Accessibility is
    /// always enabled. High quality printing includes the print permission.</summary>
    [Flags]
    public enum PdfCopyPermissions
    {
        None = 0, Print = 4, Modify = 8, Copy = 16, Annotate = 32, FillForms = 256,
        Assemble = 1024, PrintHighQuality = 2048 | Print,
        All = PrintHighQuality | Modify | Copy | Annotate | FillForms | Assemble
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Security
    {
        Security(PdfFile source,Dict settings,Crypt filter,byte[] newKey)
        {
            file = source;
            encryption = settings;
            key = newKey;
            streams = strings = embeddedFiles = filter;
            metadata = true;
        }

        // ISO 32000-2 algorithms 8 and 9. The owner calculation binds the
        // complete U entry. Both validation and wrapping salts are fresh.
        static void Wrap(Dict d,byte[] fileKey, byte[] password, bool owner)
        {
            byte[] bind = owner ? (byte[])d["U"]! : [];
            byte[] salts = RandomNumberGenerator.GetBytes(16);
            byte[] value = [..PasswordHash(6,password,salts.AsSpan(0,8),bind),..salts];
            byte[] wrapping = PasswordHash(6,password,salts.AsSpan(8,8),bind);
            try
            {
                using var aes = Aes.Create();
                aes.Key = wrapping;
                d[owner ? "O" : "U"] = value;
                d[owner ? "OE" : "UE"] = aes.EncryptCbc(fileKey,new byte[16],PaddingMode.None);
            }
            finally { CryptographicOperations.ZeroMemory(wrapping); }
        }

        // Algorithm 10 uses a single AES block, with no IV or padding.
        static byte[] PermissionBlock(byte[] fileKey, int word)
        {
            Span<byte> plain = stackalloc byte[16];
            BinaryPrimitives.WriteInt32LittleEndian(plain,word);
            plain.Slice(4,4).Fill(255);
            "Tadb"u8.CopyTo(plain[8..]);
            RandomNumberGenerator.Fill(plain[12..]);
            using var aes = Aes.Create();
            aes.Key = fileKey;
            return aes.EncryptEcb(plain,PaddingMode.None);
        }

        static byte[] NewPassword(string password,bool modern)
        {
            ArgumentNullException.ThrowIfNull(password);
            if (password.Length > 65536) throw new ArgumentException("Password input limit.");
            try
            {
                if (!modern)
                {
                    if (password.Length > 32) throw new ArgumentException("PDF 1.7 passwords are limited to 32 bytes.");
                    return LegacyPassword(password);
                }
                var text = PreparePassword(password);
                if (text.Length == 0 && password.Length != 0)
                    throw new ArgumentException("Password is empty after preparation.");
                // A stored string cannot introduce a code point that was
                // unassigned in the Unicode version of the password profile.
                if (!AssignedInProfile(text))
                    throw new ArgumentException("Password contains an unassigned character.");
                if (System.Text.Encoding.UTF8.GetByteCount(text) > 127)
                    throw new ArgumentException("Prepared PDF 2.0 passwords are limited to 127 bytes.");
                return System.Text.Encoding.UTF8.GetBytes(text);
            }
            catch (PdfPasswordException ex) { throw new ArgumentException("Password cannot be encoded for this edition.", ex); }
        }

        static int UserGrant(PdfCopyPermissions permissions)
        {
            if ((permissions & ~PdfCopyPermissions.All)!=0 || ((int)permissions & 2048)!=0 &&
                (permissions & PdfCopyPermissions.Print)==0) throw new ArgumentOutOfRangeException(nameof(permissions));
            // Set the reserved bits and the accessibility compatibility bit.
            return unchecked((int)0xfffff2c0) | (int)permissions;
        }

        internal static void ProtectNew(PdfFile source, byte[] id, string userPassword, string ownerPassword,
            PdfCopyPermissions permissions, Action<Security,Dict> write, string? edition = null, bool single = false)
        {
            bool modern = (edition ?? source.Version) == "2.0";
            if (string.IsNullOrEmpty(ownerPassword)) throw new ArgumentException("Expected a non-empty owner password.");
            int word = UserGrant(permissions);
            byte[] opening = [], owner = [], secret = [];
            try
            {
                opening = NewPassword(userPassword,modern);
                owner = NewPassword(ownerPassword,modern);
                if (!single && CryptographicOperations.FixedTimeEquals(opening,owner))
                    throw new ArgumentException("User and owner passwords must differ after preparation.");
                string method = modern ? "AESV3" : "AESV2";
                var filter = new Dict
                {
                    ["Type"]="CryptFilter", ["CFM"]=method, ["AuthEvent"]="DocOpen", ["Length"]=modern ? 32 : 16
                };
                var settings = new Dict
                {
                    ["Filter"]="Standard", ["V"]=modern ? 5 : 4, ["R"]=modern ? 6 : 4, ["P"]=word,
                    // Table 20 only assigns a top-level Length to V=2 or 3.
                    // Our AES filters already carry their byte length.
                    ["EncryptMetadata"]=true,
                    ["CF"]=new Dict { ["StdCF"]=filter }, ["StmF"]="StdCF", ["StrF"]="StdCF"
                };
                if (modern)
                {
                    secret = RandomNumberGenerator.GetBytes(32);
                    Wrap(settings,secret,opening,false);
                    Wrap(settings,secret,owner,true);
                    settings["Perms"] = PermissionBlock(secret,word);
                }
                else
                {
                    byte[] o = LegacyOwner(4,16,owner,opening,false);
                    secret = LegacyKey(4,16,opening,o,word,id,true);
                    settings["O"] = o;
                    byte[] u = [..LegacyUser(4,secret,id),..RandomNumberGenerator.GetBytes(16)];
                    settings["U"] = u;
                }
                write(new Security(source,settings,new(method),secret),settings);
            }
            finally
            {
                CryptographicOperations.ZeroMemory(opening);
                CryptographicOperations.ZeroMemory(owner);
                CryptographicOperations.ZeroMemory(secret);
            }
        }
    }
}
