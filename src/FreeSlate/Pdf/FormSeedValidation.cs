using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class FormChecks
    {
        readonly HashSet<Dict> checkedSeeds=[], checkedCertificates=[];
        int seedBytes=64*1024*1024, certificateCount=4096;

        // Tables 234/235 and 237/238. Parse declarations independently of
        // the signer. No certificate is placed in a store or trusted here.
        void CheckSeed(Dict seed,string clause)
        {
            if (!checkedSeeds.Add(seed)) return;
            void Reject(string key,string message) => Error(clause,key,message);
            if (Get(seed,"Ff") is double ff && ff>(modern ? 511 : 127) && file.Catalog.Get("Extensions")==null)
                Reject("seedFlags","Unexpected constraint flag in a signature seed dictionary.");
            if (Get(seed,"V") is { } version && (version is not (1.0 or 2.0) &&
                !(modern && version is 3.0) || modern && !file.IsInteger(version)))
                Reject("seedVersion","Invalid capability level in a signature seed dictionary.");
            if (Get(seed,"LockDocument") is not (null or "true" or "false" or "auto"))
                Reject("seedLock","LockDocument requires the name true, false or auto.");
            if (Get(seed,"AppearanceFilter") is { } appearance)
            {
                if (appearance is byte[] text) _=Text(text);
                else Reject("seedAppearance","AppearanceFilter must be a text string.");
            }
            if (Get(seed,"MDP") is { } mdp)
            {
                if (mdp is not Dict { Stream:null } policy || policy.Keys.Any(k=>k!="P") ||
                    Get(policy,"P") is { } level && (!file.IntegerValue(level) || (double)level>3))
                    Reject("seedPermission","An MDP constraint may only specify an integer P from zero through three.");
            }
            if (Get(seed,"TimeStamp") is { } ts)
            {
                if (ts is not Dict { Stream:null } timer || !Ascii(Get(timer,"URL"),url:true) ||
                    Get(timer,"Ff") is { } required && (!file.IntegerValue(required) || (double)required>1))
                    Reject("seedTime","A timestamp constraint requires an ASCII URL and an optional zero or one flag.");
            }
            if (Get(seed,"AddRevInfo") is true && Get(seed,"SubFilter") is object?[] { Length:>0 } formats &&
                formats.All(raw=>file.Resolve(raw) is "adbe.x509.rsa_sha1"))
                Reject("seedRevocation","The X.509 RSA SHA-1 encoding excludes a true AddRevInfo constraint.");
            if (Get(seed,"Cert") is not { } target) return;
            if (target is not Dict { Stream:null } cert)
            {
                Reject("seedCertificate","Cert requires a certificate seed dictionary.");
                return;
            }
            if (!checkedCertificates.Add(cert)) return;
            var old=report.ObjectNumber;
            report.ObjectNumber=cert.Number ?? old;
            try { CheckCertificateSeed(cert,clause); }
            finally { report.ObjectNumber=old; }
        }

        bool Ascii(object? value,bool url=false)
        {
            if (value is not byte[] data) return false;
            ChargeSeed(data.Length);
            if (data.Any(b=>b>=128)) return false;
            return !url || data.Length is >0 and <=65519 && data.All(b=>b is >32 and <127) &&
                Uri.TryCreate(Encoding.ASCII.GetString(data),UriKind.Absolute,out _);
        }

        void ChargeSeed(int bytes)
        {
            Step();
            if ((seedBytes-=bytes)<0)
                throw new InvalidDataException("PDF signature seed data limit.");
        }

        bool DottedOid(object? raw)
        {
            if (raw is not byte[] { Length:>0 and <=4096 } bytes || !Ascii(bytes)) return false;
            var text=Encoding.ASCII.GetString(bytes);
            if (text.Any(c=>c!='.' && !char.IsAsciiDigit(c))) return false;
            try
            {
                new AsnWriter(AsnEncodingRules.DER).WriteObjectIdentifier(text);
                return true;
            }
            catch (Exception e) when (e is ArgumentException or CryptographicException or FormatException or OverflowException)
            { return false; }
        }

        void CheckCertificateSeed(Dict seed,string clause)
        {
            void Reject(string key,string message) => Error(clause,key,message);
            if (Get(seed,"Type") is not (null or "SVCert"))
                Reject("seedCertType","The certificate seed dictionary Type must be SVCert.");
            if (Get(seed,"Ff") is { } bits && (!file.IntegerValue(bits) || ((int)(double)bits & 16)!=0 ||
                (double)bits>127 && file.Catalog.Get("Extensions")==null))
                Reject("seedCertFlags","Unexpected certificate constraint flags.");
            bool hasPolicy=Get(seed,"SignaturePolicyOID")!=null;
            foreach (string key in new[] {"Subject","Issuer","SubjectDN","OID","KeyUsage","SignaturePolicyCommitmentType"})
            {
                if (!hasPolicy && key=="SignaturePolicyCommitmentType") continue;
                if (Get(seed,key) is not { } raw) continue;
                if (raw is not object?[] values)
                {
                    Reject("seedCertArray","A list of certificate constraints must be an array.");
                    continue;
                }
                if (key=="OID" && Get(seed,"Issuer") is not object?[] { Length:>0 })
                    Reject("seedPolicyIssuer","Certificate policy OIDs require a nonempty Issuer array.");
                foreach (var item in values)
                {
                    Step();
                    object? value=file.Resolve(item);
                    switch (key)
                    {
                        case "Subject" or "Issuer":
                            if (value is not byte[] bytes || !Certificate(bytes))
                                Reject("seedCertDer","Expected a DER-encoded X.509 version 3 certificate.");
                            break;
                        case "SubjectDN":
                            if (value is not Dict { Stream:null } dn)
                            {
                                Reject("seedSubjectDN","Each subject DN constraint must be a dictionary.");
                                break;
                            }
                            foreach (var (name,v) in dn)
                            {
                                Step();
                                if (name.Length==0 || name.Any(ch=>!char.IsAsciiLetterOrDigit(ch) && ch!='.') ||
                                    file.Resolve(v) is not byte[] text)
                                    Reject("seedSubjectDN","Expected alphanumeric or dotted DN attribute names and text values.");
                                else _=Text(text);
                            }
                            break;
                        case "OID":
                            if (!DottedOid(value)) Reject("seedCertOid","Expected a dotted certificate policy identifier.");
                            break;
                        case "KeyUsage":
                            // Undefined and missing positions are wildcards.
                            // Extra characters after the first nine are ignored.
                            if (!Ascii(value)) Reject("seedKeyUsage","A key usage pattern must be an ASCII string.");
                            break;
                        case "SignaturePolicyCommitmentType":
                            if (!Ascii(value)) Reject("seedCommitment","Commitment types must be ASCII strings.");
                            break;
                    }
                }
            }
            if (Get(seed,"URL") is { } address && !Ascii(address,url:true) ||
                Get(seed,"URLType") is not (null or string))
                Reject("seedUrl","Expected a certificate URL string and a URL type name.");
            // Table 238. Without a policy OID the three subordinate
            // attributes have no meaning and are ignored.
            if (!hasPolicy) return;
            if (Get(seed,"SignaturePolicyOID") is { } oid && !DottedOid(oid))
                Reject("seedPolicyOid","Expected a dotted signature policy identifier.");
            var hash=Get(seed,"SignaturePolicyHashValue");
            var algorithm=Get(seed,"SignaturePolicyHashAlgorithm");
            if (hash is not (null or byte[]) || algorithm is not (null or string))
                Reject("seedPolicyHash","A signature policy digest requires a byte string and a named algorithm.");
            if (algorithm is string digest)
            {
                file.CheckSignatureDigestName(digest,clause);
                int length=digest switch
                {
                    "SHA1" or "RIPEMD160"=>20, "SHA256" or "SHA3-256"=>32,
                    "SHA384" or "SHA3-384"=>48, "SHA512" or "SHA3-512" or "SHAKE256"=>64, _=>0
                };
                if (hash is byte[] data && length>0 && data.Length!=length)
                    Reject("seedPolicyHash","The policy digest length does not match the specified algorithm.");
            }
        }

        bool Certificate(byte[] der)
        {
            ChargeSeed(der.Length);
            if (--certificateCount<0 || der.Length>1_048_576)
                throw new InvalidDataException("PDF signature seed certificate limit.");
            try
            {
                var reader=new AsnReader(der,AsnEncodingRules.DER);
                _=reader.ReadSequence();
                reader.ThrowIfNotEmpty();
                using var cert=X509CertificateLoader.LoadCertificate(der);
                return cert.Version==3 && cert.RawDataMemory.Span.SequenceEqual(der);
            }
            catch (Exception e) when (e is AsnContentException or CryptographicException or ArgumentException)
            { return false; }
        }
    }
}
