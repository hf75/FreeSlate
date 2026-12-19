namespace FreeSlate
{
    /// <summary>Effective operations authorized by the security handler. The raw permission
    /// integer remains available separately. Signature transform policy is independent.</summary>
    public sealed record PdfAccessRights(string Principal, bool CanPrint, bool CanPrintHighQuality,
        bool CanModify, bool CanCopy, bool CanAnnotate, bool CanFillForms, bool CanEditForms,
        bool CanExtractForAccessibility, bool CanAssemble, bool CanChangeEncryption)
    {
        internal PdfAccessRights Intersect(PdfAccessRights other) => new(Principal,
            CanPrint && other.CanPrint, CanPrintHighQuality && other.CanPrintHighQuality,
            CanModify && other.CanModify, CanCopy && other.CanCopy, CanAnnotate && other.CanAnnotate,
            CanFillForms && other.CanFillForms, CanEditForms && other.CanEditForms,
            CanExtractForAccessibility && other.CanExtractForAccessibility,
            CanAssemble && other.CanAssemble, CanChangeEncryption && other.CanChangeEncryption);

        internal static PdfAccessRights All(string principal) =>
            new(principal, true, true, true, true, true, true, true, true, true, true);
    }

    public sealed partial class PdfDocument
    {
        public PdfAccessRights AccessRights => file.AccessRights;
        internal void CheckExtraction()
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            // Validation builds a private document. It never hands the
            // parsed document, extracted bytes or page to the caller.
            if (!file.Validating && !AccessRights.CanCopy)
                throw new UnauthorizedAccessException("PDF permissions prohibit content extraction.");
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal bool IsEncrypted => security != null;

        internal void CheckAssetGrant(Dict stream)
        {
            if (!Validating && security != null && !security.AllowsExport(stream.RawRecipientGrant))
                throw new UnauthorizedAccessException("The recipient may not extract this embedded file.");
        }
        internal PdfAccessRights AccessRights => security?.AccessRights ?? PdfAccessRights.All("Unprotected");
    }

    sealed partial class Security
    {
        readonly bool ownerAuthorized;
        // ISO 32000 Tables 22 and 24. Bits are numbered starting at one.
        // Bit 2 is a master grant only for public-key recipients. With R2 the
        // later accessibility, assembly, fill and print bits are reserved.
        internal PdfAccessRights AccessRights
        {
            get
            {
                if (ownerAuthorized) return PdfAccessRights.All("Owner");
                if (Permissions is not int word)
                    return PdfAccessRights.All("EmbeddedFilesOnly") with { CanChangeEncryption = false };
                var rights = Rights(word);
                // Reading a whole page can combine both streams and strings.
                // Neither default grant supersedes restrictions on the other.
                if (publicKey && EffectiveWord(strings.RawGrant) is int other && word != other)
                    rights = rights.Intersect(Rights(other));
                return rights;
            }
        }

        internal bool AllowsExport(int? raw) => EffectiveWord(raw) is not int word || Rights(word).CanCopy;

        PdfAccessRights Rights(int word)
        {
            bool Bit(int position) => (word & (1 << (position - 1))) != 0;
            // Both public-key editions assign s3 the Standard R2
            // permission set. Its high reserved bits cannot grant
            // form filling, assembly or assistive extraction.
            bool legacy = publicKey ? file.Name(encryption.Get("SubFilter")) == "adbe.pkcs7.s3" :
                !PrivateHandler && file.Num(encryption.Get("R")) == 2;
            if (publicKey && !legacy && Bit(2)) return PdfAccessRights.All("Recipient");
            return new(publicKey ? "Recipient" : PrivateHandler ? "PrivateHandler" : "User", Bit(3), Bit(3) && (legacy || Bit(12)),
                Bit(4), Bit(5), Bit(6), Bit(6) || !legacy && Bit(9), Bit(4) && Bit(6),
                file.Version == "2.0" || Bit(5) || !legacy && Bit(10), Bit(4) || !legacy && Bit(11), false);
        }
    }
}
