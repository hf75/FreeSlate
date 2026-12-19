using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // Match constraints against the copy inside the signed prefix. In
    // particular, a later replacement of SV cannot weaken an earlier rule
    // or make a previously permitted signature appear to violate that rule.
    void CheckAppliedSeeds(PdfDiagnostics output,CancellationToken token)
    {
        int work=300_000,remaining=64*1024*1024;
        int? previous=output.ObjectNumber;
        try
        {
            for (int i=0;i<Signatures.Count;i++)
            {
                token.ThrowIfCancellationRequested();
                var item=Signatures[i];
                if (!item.CoversCurrentFile || item.CoveredRevision!=Revisions.Count ||
                    file.Dictionary(signatureOwners[i]?.Get("SV")) is not { Stream:null } seed) continue;
                output.ObjectNumber=seed.Number ?? signatureOwners[i]?.Number;
                var checks=new AppliedSeed(this,output,i,seed,token,work,remaining);
                checks.Check();
                work=checks.Work;
                remaining=checks.Bytes;
            }
        }
        catch (Exception ex) when (PdfDiagnostics.CanReport(ex) ||
            ex is AsnContentException or CryptographicException)
        {
            output.Add(Version=="2.0" ? "12.7.5.5" : "12.7.4.5","form.seedNotVerified",
                "The local evidence or budget was insufficient for additional signature seed checks.","Limitation");
        }
        finally { output.ObjectNumber=previous; }
    }

    sealed class AppliedSeed(PdfDocument doc,PdfDiagnostics output,int index,Dict seed,CancellationToken token,int work,int bytes)
    {
        readonly PdfFile file=doc.file;
        readonly PdfSignature item=doc.Signatures[index];
        readonly Dict signature=doc.signatures[index];
        readonly string clause=doc.Version=="2.0" ? "12.7.5.5" : "12.7.4.5";
        public int Work=work, Bytes=bytes;

        void Charge(int length=0)
        {
            token.ThrowIfCancellationRequested();
            if (--Work<0 || (Bytes-=length)<0)
                throw new InvalidDataException("PDF signature seed comparison limit.");
        }

        void Issue(string code,string message,bool limitation=false)
        {
            // An explicit policy can replace a workflow constraint. A static
            // file inspection has no authority to accept that replacement.
            if (item.Pades?.Policy!=null && SeedPolicyEntry("form."+code)!=null) limitation=true;
            output.Add(clause,"form."+code,SeedRevisionPrefix(item.CoveredRevision!.Value)+message,
                limitation ? "Limitation" : "Error");
        }

        int Flags(Dict source)
        {
            var value=file.Resolve(source.Get("Ff"));
            return file.IntegerValue(value) ? (int)(double)value! : 0;
        }

        IEnumerable<object> Entries(object? source)
        {
            foreach (var raw in file.Array(source))
            {
                Charge();
                if (file.Resolve(raw) is not { } entry) continue;
                if (entry is byte[] data) Charge(data.Length);
                yield return entry;
            }
        }

        public void Check()
        {
            Charge();
            if (item.Integrity!="Match")
            {
                Issue("seedNotVerified","A signature with unverified integrity cannot establish compliance with seed constraints.",true);
                return;
            }
            int flags=Flags(seed);
            object? Get(string key) => file.Resolve(seed.Get(key));
            bool Requires(int mask) => (flags&mask)!=0;
            if (Requires(1) && Get("Filter") is string handler && file.Name(signature.Get("Filter"))!=handler)
                Issue("seedHandlerMismatch","The declared signing handler differs from the mandatory filter.");
            if (Requires(2) && Get("SubFilter") is object?[] formats &&
                !Entries(formats).OfType<string>().Contains(item.SubFilter,StringComparer.Ordinal))
                Issue("seedEncodingMismatch","The signature does not use a permitted encoding.");
            if (Requires(8))
            {
                bool present=file.Resolve(signature.Get("Reason"))!=null;
                var reasons=Get("Reasons") as object?[];
                bool omit=reasons==null || reasons is [var dot] && file.Text(dot)==".";
                if (omit ? present : !present || !Entries(reasons).OfType<byte[]>().Any(x=>file.Text(x)==item.Reason))
                    Issue("seedReasonMismatch","The signature reason does not meet the mandatory constraint.");
            }
            if (Requires(16) && Get("LegalAttestation") is object?[] attestations)
            {
                var attestation=file.Resolve(file.Dictionary(file.Catalog.Get("Legal"))?.Get("Attestation"));
                if (attestation is not byte[] data ||
                    !Entries(attestations).OfType<byte[]>().Any(x=>file.Text(x)==file.Text(data)))
                    Issue("seedLegalMismatch","The legal attestation does not satisfy the required values.");
            }
            doc.signaturePaths.TryGetValue(index,out var input);
            if (Requires(32) && Get("AddRevInfo") is true)
            {
                if (input==null || input.SignedCrls.Count==0 && input.SignedOcsp.Count==0)
                    Issue("seedRevocationMissing","The signature lacks the required signed revocation evidence.");
                else Issue("seedRevocationTrust","Checking the revocation information requires a separate trust decision.",true);
            }
            // EC3 #158. A mechanism prescribing its own digest takes
            // precedence over the seed preference.
            if (Requires(64) && Get("DigestMethod") is object?[] digests &&
                item.SubFilter is not ("adbe.x509.rsa_sha1" or "adbe.pkcs7.sha1") &&
                item.SignatureAlgorithm is not ("Ed25519" or "Ed448") &&
                (doc.Version=="2.0" || item.SignatureAlgorithm!="DSA") &&
                !Entries(digests).OfType<string>().Contains(item.DigestAlgorithm,StringComparer.Ordinal))
                Issue("seedDigestMismatch","The digest is outside the permitted set.");
            var rules=doc.DeclaredRestrictions.Transforms.Where(x=>x.SignatureIndex==index).ToArray();
            if (file.Resolve(file.Dictionary(seed.Get("MDP"))?.Get("P")) is double requested)
            {
                int level=rules.FirstOrDefault(x=>x.Method=="DocMDP" && x.Enforced)?.PermissionLevel ?? 0;
                if (requested!=level) Issue("seedMdpMismatch","The approval or certification level differs from MDP.");
            }
            if (Requires(128) && Get("LockDocument") is string request && request is "true" or "false")
            {
                bool locked=rules.Any(x=>x.Enforced && x.PermissionLevel==1);
                if (locked!=(request=="true"))
                    Issue("seedLockMismatch","The signature has a different document locking permission.");
            }
            if (Requires(256) && Get("AppearanceFilter")!=null)
                Issue("seedAppearanceUnknown","A named appearance in a signing application cannot be confirmed from the file.",true);
            if (file.Dictionary(seed.Get("TimeStamp")) is { } time && Flags(time)==1 &&
                !item.SignatureTimestamps.Any(x=>x.Integrity=="Match" && x.ImprintMatches==true))
                Issue("seedTimestampMissing","The mandatory signature timestamp is missing or invalid.");
            if (Get("Cert") is Dict { Stream:null } cert && (Flags(cert)!=0 || cert.ContainsKey("SignaturePolicyOID")))
                CheckSigner(cert,input);
        }

        void CheckSigner(Dict constraints,CmsPathInput? input)
        {
            var saved=output.ObjectNumber;
            output.ObjectNumber=constraints.Number ?? saved;
            try
            {
                int flags=Flags(constraints);
                bool Required(int mask,string key) => (flags&mask)!=0 && file.Resolve(constraints.Get(key)) is object?[];
                if (file.Resolve(constraints.Get("SignaturePolicyOID")) is byte[] oid)
                    CheckPolicy(constraints,oid);
                if ((flags&64)!=0 && constraints.Get("URL")!=null && file.Name(constraints.Get("URLType"),"Browser")!="Browser")
                    Issue("seedEnrollment","Use of the credential provider could not be verified.",true);
                if ((flags&47)==0) return;
                if (input==null)
                {
                    Issue("seedSignerUnknown","The signing certificate is not available.",true);
                    return;
                }
                var set = new AsnReader(input.Certificates,AsnEncodingRules.DER)
                    .ReadSetOf(new Asn1Tag(TagClass.ContextSpecific,0,true));
                var certificates=new List<X509Certificate2>();
                X509Certificate2? signer=null;
                try
                {
                    while (set.HasData)
                    {
                        var der=set.ReadEncodedValue();
                        Charge(der.Length);
                        if (der.Span[0]!=0x30) continue;
                        if (certificates.Count>=128 || der.Length>1_048_576)
                            throw new InvalidDataException("Signature seed certificate set limit.");
                        var certificate=X509CertificateLoader.LoadCertificate(der.Span);
                        certificates.Add(certificate);
                        if (Convert.ToHexString(SHA256.HashData(der.Span))==item.CertificateSha256)
                            signer=certificate;
                    }
                    if (signer==null)
                    {
                        Issue("seedSignerUnknown","The embedded signer could not be identified.",true);
                        return;
                    }
                    if (Required(1,"Subject") && !Entries(constraints.Get("Subject"))
                        .OfType<byte[]>().Any(x=>x.AsSpan().SequenceEqual(signer.RawDataMemory.Span)))
                        Issue("seedSubjectMismatch","The signer is outside the required certificate list.");
                    if (Required(2,"Issuer")) CheckIssuers(signer,certificates,constraints);
                    if (Required(4,"OID")) CheckPolicies(signer,constraints);
                    if (Required(8,"SubjectDN")) CheckNames(signer,constraints);
                    if (Required(32,"KeyUsage")) CheckUsage(signer,constraints);
                }
                finally { foreach (var c in certificates) c.Dispose(); }
            }
            finally { output.ObjectNumber=saved; }
        }

        void CheckPolicy(Dict constraints,byte[] oid)
        {
            if (item.Pades?.Policy is not { } policy)
            {
                Issue("seedPolicyUnknown","No signed policy reference is available for comparison.",true);
                return;
            }
            object? Get(string name) => file.Resolve(constraints.Get(name));
            if (policy.Id!=file.Text(oid) || Get("SignaturePolicyHashAlgorithm") is string algorithm &&
                algorithm!=policy.DigestAlgorithm || Get("SignaturePolicyHashValue") is byte[] digest &&
                Convert.ToHexString(digest)!=policy.DigestHex ||
                item.Pades.CommitmentType is string commitment && Get("SignaturePolicyCommitmentType") is object?[] values &&
                !Entries(values).OfType<byte[]>().Any(value=>file.Text(value) is "" || file.Text(value)==commitment))
                Issue("seedPolicyMismatch","The signed policy or commitment differs from the selected field policy.");
        }

        void CheckUsage(X509Certificate2 signer,Dict constraints)
        {
            if (signer.Extensions["2.5.29.15"] is not X509KeyUsageExtension usage)
            {
                Issue("seedUsageMismatch","The signer lacks the required key usage extension.");
                return;
            }
            X509KeyUsageFlags[] order=[X509KeyUsageFlags.DigitalSignature,X509KeyUsageFlags.NonRepudiation,
                X509KeyUsageFlags.KeyEncipherment,X509KeyUsageFlags.DataEncipherment,X509KeyUsageFlags.KeyAgreement,
                X509KeyUsageFlags.KeyCertSign,X509KeyUsageFlags.CrlSign,X509KeyUsageFlags.EncipherOnly,
                X509KeyUsageFlags.DecipherOnly];
            foreach (var pattern in Entries(constraints.Get("KeyUsage")).OfType<byte[]>())
            {
                bool permitted=true;
                for (int i=0;i<Math.Min(pattern.Length,order.Length);i++)
                {
                    bool set=(usage.KeyUsages&order[i])!=0;
                    if (pattern[i]=='1' && !set || pattern[i]=='0' && set) { permitted=false; break; }
                }
                if (permitted) return;
            }
            Issue("seedUsageMismatch","The signing key usage does not satisfy any permitted pattern.");
        }

        void CheckNames(X509Certificate2 signer,Dict constraints)
        {
            HashSet<(string,string)> names=[];
            var rdns=new AsnReader(signer.SubjectName.RawData,AsnEncodingRules.DER).ReadSequence();
            while (rdns.HasData)
            {
                var set=rdns.ReadSetOf();
                while (set.HasData)
                {
                    Charge();
                    var pair=set.ReadSequence();
                    string oid=pair.ReadObjectIdentifier();
                    var tag=pair.PeekTag();
                    if (tag.TagClass!=TagClass.Universal || tag.TagValue is not (12 or 18 or 19 or 20 or 22 or 26 or 30))
                    {
                        Issue("seedNameUnknown","A subject attribute uses an unsupported ASN.1 string form.",true);
                        return;
                    }
                    string value=pair.ReadCharacterString((UniversalTagNumber)tag.TagValue);
                    pair.ThrowIfNotEmpty();
                    names.Add((oid,value));
                }
            }
            foreach (var part in Entries(constraints.Get("SubjectDN")).OfType<Dict>())
                foreach (var (key,raw) in part)
                {
                    Charge();
                    string? oid=key.ToUpperInvariant() switch
                    {
                        "C"=>"2.5.4.6", "CN"=>"2.5.4.3", "O"=>"2.5.4.10", "OU"=>"2.5.4.11",
                        "S" or "ST"=>"2.5.4.8", "L"=>"2.5.4.7", "STREET"=>"2.5.4.9",
                        "SN" or "SURNAME"=>"2.5.4.4", "G" or "GIVENNAME"=>"2.5.4.42",
                        "TITLE"=>"2.5.4.12", "SERIALNUMBER"=>"2.5.4.5", "POSTALCODE"=>"2.5.4.17",
                        "E" or "EMAILADDRESS"=>"1.2.840.113549.1.9.1", "DC"=>"0.9.2342.19200300.100.1.25",
                        "UID"=>"0.9.2342.19200300.100.1.1",
                        _=>key.Length>0 && char.IsAsciiDigit(key[0]) ? key : null
                    };
                    if (oid==null)
                        Issue("seedNameUnknown","A mandatory subject attribute has an unrecognized name.",true);
                    else if (file.Resolve(raw) is byte[] data)
                    {
                        Charge(data.Length);
                        if (!names.Contains((oid,file.Text(data))))
                            Issue("seedNameMismatch","A mandatory subject attribute was not matched.");
                    }
                }
        }

        void CheckPolicies(X509Certificate2 signer,Dict constraints)
        {
            var required=Entries(constraints.Get("OID")).OfType<byte[]>()
                .Select(x=>Encoding.ASCII.GetString(x)).ToHashSet(StringComparer.Ordinal);
            if (signer.Extensions["2.5.29.32"] is { } extension)
            {
                var policies=new AsnReader(extension.RawData,AsnEncodingRules.DER).ReadSequence();
                while (policies.HasData)
                {
                    Charge();
                    required.Remove(policies.ReadSequence().ReadObjectIdentifier());
                }
            }
            if (required.Count>0) Issue("seedCertPolicyMismatch","A required certificate policy is absent.");
        }

        void CheckIssuers(X509Certificate2 signer,List<X509Certificate2> embedded,Dict constraints)
        {
            // Path membership only. Candidate issuers are temporary end
            // points for this comparison and confer no application trust.
            var issuers=new Dictionary<string,X509Certificate2>(StringComparer.Ordinal);
            try
            {
                foreach (var der in Entries(constraints.Get("Issuer")).OfType<byte[]>())
                {
                    if (issuers.Count>=128 || der.Length>1_048_576)
                        throw new InvalidDataException("Signature seed issuer list limit.");
                    string id=Convert.ToHexString(SHA256.HashData(der));
                    if (!issuers.ContainsKey(id)) issuers.Add(id,X509CertificateLoader.LoadCertificate(der));
                }
                using var chain=new X509Chain();
                var policy=chain.ChainPolicy;
                policy.DisableCertificateDownloads=true;
                policy.RevocationMode=X509RevocationMode.NoCheck;
                policy.TrustMode=X509ChainTrustMode.CustomRootTrust;
                policy.VerificationFlags=X509VerificationFlags.IgnoreNotTimeValid;
                foreach (var candidate in issuers.Values)
                {
                    policy.CustomTrustStore.Add(candidate);
                    policy.ExtraStore.Add(candidate);
                }
                var embeddedIds=new HashSet<string>();
                foreach (var certificate in embedded)
                {
                    policy.ExtraStore.Add(certificate);
                    embeddedIds.Add(certificate.GetCertHashString(HashAlgorithmName.SHA256));
                }
                _=chain.Build(signer);
                if (chain.ChainStatus.Any(x=>(x.Status & ~(X509ChainStatusFlags.UntrustedRoot |
                    X509ChainStatusFlags.PartialChain | X509ChainStatusFlags.NotTimeValid))!=0))
                {
                    Issue("seedIssuerUnknown","The offline issuer path cannot establish this mandatory constraint.",true);
                    return;
                }
                for (int i=1;i<chain.ChainElements.Count;i++)
                {
                    var id=chain.ChainElements[i].Certificate.GetCertHashString(HashAlgorithmName.SHA256);
                    if (issuers.ContainsKey(id)) return;
                    if (!embeddedIds.Contains(id))
                    {
                        Issue("seedIssuerUnknown","An issuer path needs certificates not supplied in the signed data.",true);
                        return;
                    }
                }
                if (signer.SubjectName.RawData.AsSpan().SequenceEqual(signer.IssuerName.RawData) &&
                    issuers.ContainsKey(item.CertificateSha256)) return;
                if (chain.ChainStatus.Any(x=>x.Status.HasFlag(X509ChainStatusFlags.PartialChain)))
                    Issue("seedIssuerUnknown","A partial chain is insufficient to identify the issuer.",true);
                else Issue("seedIssuerMismatch","The signing chain lacks an issuer in the permitted set.");
            }
            finally { foreach (var c in issuers.Values) c.Dispose(); }
        }
    }
}
