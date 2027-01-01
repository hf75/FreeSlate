using System.Xml;
using FreeSlate.Vba;

namespace FreeSlate.Opc;

/// <summary>
/// The digital signatures of a file of Word, Excel or PowerPoint (.docx, .xlsx, .xlsb, .pptx, the templates and those with macros)
/// taken as it is, without opening the document: signing it as Office does (File &gt; Info &gt; Protect &gt; Add a Digital Signature),
/// judging the signatures it has, and taking them away. Nothing else of the file changes, but for the little Office itself would change
/// as soon as it opened it, which it takes for a change made after the signature: see <see cref="Sign(byte[], DocumentSigner[])"/>. A
/// document that is open is signed when it is saved (<see cref="OpenDocumentSecurity.Signers"/>), and tells of its signatures itself
/// (VerifySignatures).
/// </summary>
/// <remarks>
/// Nothing is looked for in the stores of the machine and nobody is asked: the caller brings the certificate with its key, and says
/// whom to trust.
/// </remarks>
public static class OfficeSignatures
{
    /// <summary>
    /// Signs a file. The signatures it has stay beside the new ones. What a signature covers is what Office wants covered: all of the
    /// document, but not its properties, its picture and the data of its own (custom XML), which may be changed in a signed file.
    /// </summary>
    /// <remarks>
    /// A file with its first signature gets what Office would give it on opening, so that it stays valid there: content controls the text
    /// of the data they are bound to, a presentation the properties of its view where it has none, a link to a place in the file the
    /// form other programs write it in, a sheet an identity of its own where another has the same, a map of XML data the words Excel has
    /// for it, and a part with an apostrophe in its name another name; relationships that lead nowhere go where nothing names them. One
    /// thing cannot be helped: Excel calls every signature of a workbook broken that has an option button among its form controls, also
    /// of one it saved itself.
    /// </remarks>
    /// <param name="file">The bytes of the file.</param>
    /// <param name="signers">Who signs it, one after the other.</param>
    /// <returns>The bytes of the signed file.</returns>
    /// <exception cref="NotSupportedException">The file is none of these, or a signer brings an OpenPGP key.</exception>
    /// <exception cref="InvalidOperationException">The macros are to be signed of a file that has none; the file has a part missing that something in it names; or a signer says what has no place in a signature.</exception>
    /// <exception cref="InvalidDataException">The file is damaged.</exception>
    /// <exception cref="PasswordException">The file is encrypted.</exception>
    public static byte[] Sign(byte[] file, params DocumentSigner[] signers) => Sign(file, null, signers);

    /// <summary>Signs a file that is encrypted with a password, which the signed one is encrypted with again.</summary>
    /// <exception cref="PasswordException">The password does not open the file.</exception>
    public static byte[] Sign(byte[] file, string? password, params DocumentSigner[] signers)
    {
        ArgumentNullException.ThrowIfNull(signers);
        return Within(file, password, plain => signers.Length == 0 ? plain : PackageSigner.Sign(plain, signers));
    }

    /// <summary>
    /// Takes all signatures off a file. Nothing of the document changes, which its signature lines stay in: they can be signed again.
    /// </summary>
    /// <param name="scope">The document's signatures, or those of its macros.</param>
    /// <returns>The bytes of the file without them; a file that has none is given back as it is.</returns>
    /// <exception cref="InvalidDataException">The file is damaged.</exception>
    /// <exception cref="PasswordException">The file is encrypted, and the password does not open it.</exception>
    public static byte[] Remove(byte[] file, string? password = null, SignatureScope scope = SignatureScope.Document) => Within(file, password, plain => PackageSigner.Without(plain, scope, null));

    /// <summary>Takes one signature off a file, one of those <see cref="Verify"/> gives; the others stay and hold.</summary>
    /// <exception cref="ArgumentException">The file has no such signature.</exception>
    public static byte[] Remove(byte[] file, PackageSignature signature, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(signature);
        return Within(file, password, plain => PackageSigner.Without(plain, SignatureScope.Document, signature.Part));
    }

    /// <summary>The digital signatures of a file, held against it: whose they are, what was said with them, and whether something was changed since. An empty list for one nobody signed.</summary>
    /// <param name="trust">Whom to trust; without it no signature is better than <see cref="SignatureState.Untrusted"/>.</param>
    /// <exception cref="PasswordException">The file is encrypted, and the password does not open it.</exception>
    /// <exception cref="InvalidDataException">The bytes are no file of Office.</exception>
    public static IReadOnlyList<PackageSignature> Verify(byte[] file, SignatureTrust? trust = null, string? password = null) => Of(file, password, package => PackageSignatures.Read(package, trust));

    /// <summary>
    /// The lines a document or workbook has for signatures (Insert &gt; Signature Line), signed or not: a signature made on one names it
    /// (<see cref="PackageSignature.Line"/>), and who is to sign one does so by its id (<see cref="DocumentSigner.Line"/>).
    /// </summary>
    /// <exception cref="PasswordException">The file is encrypted, and the password does not open it.</exception>
    /// <exception cref="InvalidDataException">The bytes are no file of Office.</exception>
    public static IReadOnlyList<SignatureLine> Lines(byte[] file, string? password = null) => Of(file, password, PackageSignatures.Lines);

    /// <summary>
    /// The signatures of the macros of a file (.xlsm, .docm, .pptm and the like), one of each generation there is, held against them. They are
    /// apart from those of the document: neither covers the other. An empty list where the file has no macros, or nobody signed them.
    /// </summary>
    /// <exception cref="PasswordException">The file is encrypted, and the password does not open it.</exception>
    /// <exception cref="InvalidDataException">The bytes are no file of Office, or the macros are damaged.</exception>
    public static IReadOnlyList<VbaSignature> VerifyMacros(byte[] file, string? password = null) => Of(file, password, package => VbaProject.Read(package)?.Signatures ?? []);

    /// <summary>What a file says when it is asked.</summary>
    static T Of<T>(byte[] file, string? password, Func<OpcPackage, T> asked)
    {
        ArgumentNullException.ThrowIfNull(file);
        try
        {
            using var package = OpcPackage.Open(file, password);
            return asked(package);
        }
        catch (XmlException e)
        {
            throw Damaged(e);
        }
    }

    static InvalidDataException Damaged(XmlException e) => new("The file is damaged: " + e.Message, e);

    /// <summary>What becomes of a file, which is taken out of its encryption for that and put back.</summary>
    static byte[] Within(byte[] file, string? password, Func<byte[], byte[]> change)
    {
        ArgumentNullException.ThrowIfNull(file);
        try
        {
            if (file is not [0xD0, 0xCF, _, _, _, _, _, _, ..] || !OpcPackage.IsEncrypted(file))
                return change(file);
            var plain = OpcPackage.Decrypt(file, password);
            var changed = change(plain);
            // One that opens without a password was encrypted with the one Office has for such files, and is again.
            return ReferenceEquals(plain, changed) ? file : OfficeCrypto.Encrypt(changed, password ?? OfficeCrypto.DefaultPassword);
        }
        catch (XmlException e)
        {
            throw Damaged(e);
        }
    }
}
