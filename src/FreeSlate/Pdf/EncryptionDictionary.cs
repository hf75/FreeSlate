using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Table 20. A preferred handler can be application-specific. A
    // different handler may act only on a format named by SubFilter.
    internal bool UsesRecipientFormat(Dict? d) => d!=null && Name(d.Get("Filter")) switch
    {
        "Adobe.PubSec" => true,
        "Standard" or "" => false,
        _ => Name(d.Get("SubFilter")) is "adbe.pkcs7.s3" or "adbe.pkcs7.s4" or "adbe.pkcs7.s5"
    };

    Security? OpenProtection(string? password, X509Certificate2? certificate,PdfPrivateSecurityHandler? handler)
    {
        if (trailer.Get("Encrypt")==null)
        {
            if (handler!=null) throw new InvalidDataException("A private handler needs an encrypted PDF.");
            return null;
        }
        if (Validating) CheckEncryptedIdentifiers();
        if (Dictionary(trailer.Get("Encrypt")) is not { Stream:null } encryption)
        {
            Violation("7.6","EncryptionDictionary","Encrypt must resolve to a dictionary.");
            throw new InvalidDataException("Missing PDF encryption dictionary.");
        }
        var filter=Resolve(encryption.Get("Filter"));
        var sub=Resolve(encryption.Get("SubFilter"));
        if (Validating)
        {
            if (filter is not string { Length:>0 })
                Violation("7.6","EncryptionHandler","The security handler requires a Filter name.");
            if (sub is not (null or string { Length:>0 }))
                Violation("7.6","EncryptionFormat","SubFilter must be a name when present.");
            // For a file labelled 1.x the catalog may later select 2.0.
            // Table 20 switched V from a number to an integer.
            if (Resolve(encryption.Get("V")) is not (1d or 2d or 4d or 5d or 6d))
                Violation("7.6","EncryptionVersion","Expected a supported algorithm code in the encryption dictionary.");
            var set=Resolve(encryption.Get("CF"));
            if (set is not (null or Dict { Stream:null }))
                Violation("7.6","CryptFilterDictionary","Expected a dictionary of named crypt filters.");
            foreach (string key in new[] { "StmF","StrF","EFF" })
                if (Resolve(encryption.Get(key)) is { } value &&
                    (value is not string id || id!="Identity" && (set as Dict)?.Get(id)==null))
                    Violation("7.6","CryptFilterName",$"Expected /{key} to name /Identity or a declared crypt filter.");
            foreach (string key in new[] { "O","U","OE","UE","Perms","KDFSalt" })
                if (encryption.Get(key) is Reference)
                    Violation("7.6","IndirectEncryptionString","Strings in the encryption dictionary must be direct objects.");
        }
        if (handler!=null)
        {
            if (filter is not string id || id!=handler.Filter || id is "Adobe.PubSec" or "Standard" ||
                UsesRecipientFormat(encryption))
                throw new NotSupportedException("The private handler does not match the document.");
            return new Security(this,encryption,handler);
        }
        if (UsesRecipientFormat(encryption))
        {
            if (Validating && sub is not string { Length:>0 })
                Violation("7.6","RecipientFormat","A public-key security handler requires a SubFilter name.");
            return new Security(this,encryption,certificate);
        }
        return new Security(this,encryption,Array(trailer.Get("ID")).FirstOrDefault() as byte[] ?? [],password ?? "");
    }

    // An earlier Encrypt dictionary left at its original physical
    // address still holds clear handler fields. Never extend this
    // exception to a newly written object reusing that object number.
    HashSet<Reference>? previousEncryptionDictionaries;
    bool PriorProtection(Reference id,object? value) =>
        previousEncryptionDictionaries?.Contains(id)==true && value is Dict { Stream:null } d &&
        d.Get("Filter") is string && d.Get("V") is double;

    // The Encrypt entries to compare are the entries as stored, not
    // resolved objects reconstructed under the most recent index. For a
    // direct dictionary ignore key order, preserve references and compare
    // byte strings without including their content in diagnostics.
    void CheckEncryptionHistory()
    {
        if (Version!="2.0" || Revisions.Count<2) return;
        object? previous=null;
        foreach (var save in Revisions)
        {
            diagnostics!.Cancellation.ThrowIfCancellationRequested();
            if (!sectionDictionaries.TryGetValue(save.CrossReferenceOffset,out var section)) continue;
            var current=section.Get("Encrypt");
            if (previous!=null && current!=null && !SameDeclaration(previous,current))
            {
                diagnostics.Advise("ChangedEncryptionEntry",
                    "Use identical Encrypt entries in successive trailers of an encrypted PDF.",
                    clause:"7.6.2");
                return;
            }
            previous=current;
        }
    }

    static bool SameDeclaration(object? a, object? b)
    {
        if (ReferenceEquals(a,b)) return true;
        if (a is byte[] bytes && b is byte[] other)
            return CryptographicOperations.FixedTimeEquals(bytes,other);
        if (a is object?[] items && b is object?[] values)
        {
            if (items.Length!=values.Length) return false;
            for (int i=0;i<items.Length;i++)
                if (!SameDeclaration(items[i],values[i])) return false;
            return true;
        }
        if (a is Dict left && b is Dict right)
        {
            foreach (var (name,value) in left)
                if (!SameDeclaration(value,right.Get(name))) return false;
            return right.All(pair=>pair.Value==null || left.ContainsKey(pair.Key));
        }
        return Equals(a,b);
    }
}
