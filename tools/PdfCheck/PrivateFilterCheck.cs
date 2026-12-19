using FreeSlate;
using System.Security.Cryptography;
using System.Text.Json;

// Test the provider boundary using a reversible, labelled test encoding,
// never a cryptographic algorithm. The only recognized name is XXFixture.
// No installed providers, keys or callback destinations are read from a PDF.
internal static class PrivateFilterCheck
{
    internal static int Run(string path,string mode)
    {
        var requests=new List<object>();
        var objects=new List<object>();
        int requested=0;
        var provider=new PdfPrivateSecurityHandler("XXFixture",request=>
        {
            string label=request.Name switch
            {
                "XXPages" or "XXFiles" or "XXStrings" => request.Name, _=>"Unknown"
            };
            requests.Add(new
            {
                Filter=label,request.AuthEvent,request.Version,
                Format=request.SubFilter=="XXEnvelope",
                HasId=request.DocumentId.Span.SequenceEqual("test-security-id"u8),
                Private=request.EncryptionDictionary.Span.IndexOf("/XXOwner"u8)>=0 &&
                    request.FilterDictionary.Span.IndexOf("/XXEntry"u8)>=0
            });
            if (mode=="deny" || request.AuthEvent=="EFOpen" && ++requested==2) return null;
            var grants=PdfCopyPermissions.Modify|PdfCopyPermissions.Copy|PdfCopyPermissions.Print;
            if (mode=="restrict" && label=="XXStrings" || mode=="noexport" && label=="XXFiles")
                grants&=~PdfCopyPermissions.Copy;
            return new PdfPrivateAccess(grants,item=>
            {
                objects.Add(new
                {
                    Filter=label,item.ObjectNumber,item.Generation,item.IsStream,item.IsEmbeddedFile,
                    HasParameter=item.DecodeParameters.Span.IndexOf("/XXParameter"u8)>=0
                });
                var data=item.Input.Span;
                if (data.Length<3 || data[0]!='!' || data[1]!=item.ObjectNumber || data[2]!=item.Generation)
                    throw new InvalidDataException("Incorrect test object address.");
                var result=data[3..].ToArray();
                Array.Reverse(result);
                return result;
            });
        });
        using var output=new MemoryStream();
        try
        {
            using var input=File.OpenRead(path);
            using var doc=PdfDocument.OpenWithSecurityHandler(input,provider);
            bool title=doc.Title=="Synthetic title";
            bool readable=false;
            try { readable=doc.Scene(1)!=null; }
            catch (UnauthorizedAccessException) { }
            var attempts=new List<string>();
            if (doc.Attachments.Count!=0)
            {
                for (int i=0;i<3;i++)
                {
                    try { attempts.Add(Convert.ToHexString(SHA256.HashData(doc.ReadAttachment(0)))); }
                    catch (UnauthorizedAccessException) { attempts.Add("denied"); }
                }
            }
            string revision;
            try
            {
                doc.WriteIncrementalCopy(output,new PdfRevisionEdit { Pages=[new(1) { Rotation=90 }] });
                revision="emitted";
            }
            catch (Exception ex) { revision=ex.GetType().Name; }
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                Title=title,Readable=readable,Requests=requests,Objects=objects,Attempts=attempts,
                doc.AccessRights,Revision=revision,Bytes=output.Length
            }));
            return 0;
        }
        catch (Exception ex)
        {
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                Error=ex.GetType().Name,Requests=requests,Objects=objects,Bytes=output.Length
            }));
            return 2;
        }
    }
}
