using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using FreeSlate;

static class UnicodeProfileCheck
{
    // Fixed public Unicode sequences only. No credentials or documents
    // are accepted by this test command. Keep ranges small enough to
    // locate a Unicode table mismatch on a different runtime.
    internal static void Run()
    {
        const int stride=4096;
        int checkedStrings=0,prohibited=0,queryOnly=0,removed=0;
        var blocks=new List<string>();
        using var hash=IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        for (int first=0; first<=0x10ffff; first+=stride)
        {
            for (int c=first; c<first+stride; c++)
            {
                if (!Rune.IsValid(c)) continue;
                string value=char.ConvertFromUtf32(c);
                Check(value);
                if (FreeSlate.Pdf.Security.AssignedInProfile(value))
                {
                    Check("A"+value);
                    Check("\u0627"+value+"\u0627");
                    Check("\u0627"+value);
                }
            }
            blocks.Add(Convert.ToHexString(hash.GetHashAndReset()));
        }
        Console.WriteLine(JsonSerializer.Serialize(new{stride,checkedStrings,prohibited,queryOnly,removed,blocks}));

        void Check(string input)
        {
            checkedStrings++;
            Span<byte> record=stackalloc byte[256];
            int length=0,code;
            try
            {
                string result=FreeSlate.Pdf.Security.PreparePassword(input);
                length=Encoding.UTF8.GetBytes(result,record[4..]);
                bool allow=FreeSlate.Pdf.Security.AssignedInProfile(result);
                if (!allow) queryOnly++;
                else if (length==0) removed++;
                code=allow ? length : -length-2;
            }
            catch (PdfPasswordException) { prohibited++; code=-1; }
            BinaryPrimitives.WriteInt32LittleEndian(record,code);
            hash.AppendData(record[..(4+length)]);
        }
    }
}
