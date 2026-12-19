using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // A wrapper is useful precisely when the handler is unavailable.
        // Inspect only the active directory and the clear Encrypt declaration.
        // No recovery scan, authentication, page lookup or payload rewriting.
        internal static string DeclaredHandler(byte[] bytes)
        {
            _=new PdfFile(bytes,out string handler);
            return handler;
        }

        PdfFile(byte[] bytes,out string handler)
        {
            int end=bytes.Length;
            while (end>0 && Lexer.Space(bytes[end-1])) end--;
            int last=bytes.AsSpan(0,end).LastIndexOf("startxref"u8);
            if (last<0 || !bytes.AsSpan(0,end).EndsWith("%%EOF"u8))
                throw new InvalidDataException("Expected a PDF payload with a final directory.");
            int header=FindHeader(bytes,last,out bool absolute);
            headerPosition=absolute ? header : 0;
            data=header==0 || absolute ? bytes : bytes[header..];
            last-=bytes.Length-data.Length;
            Version=Encoding.ASCII.GetString(data,headerPosition+5,3);
            if (!IsVersion(Version) || last<=headerPosition+8)
                throw new InvalidDataException("Invalid PDF payload header.");
            VersionCompatibility=new("Supported",Version,null);
            Catalog=new();
            var tail=Lex(data,last+9);
            int start=tail.Integer();
            int cursor=tail.Position;
            while (cursor<data.Length && Lexer.Space(data[cursor])) cursor++;
            if (start<=headerPosition || start>=last || cursor!=end-5-(bytes.Length-data.Length))
                throw new InvalidDataException("Invalid PDF payload directory address.");
            ReadIndex(start);
            if (cyclicHistory || trailer.Get("Root") is not Reference root ||
                !index.TryGetValue(root.Id,out var record) || record.Offset<0 || record.Generation!=root.Generation ||
                trailer.Get("Encrypt") is Reference enc && (!index.TryGetValue(enc.Id,out var entry) ||
                entry.Container!=0 || entry.Generation!=enc.Generation || entry.Offset<0))
                throw new InvalidDataException("Invalid PDF payload references.");
            if (Dictionary(trailer.Get("Encrypt")) is not { Stream:null } encryption ||
                encryption.Get("Filter") is not string { Length:>0 and <=127 } name)
                throw new InvalidDataException("The payload must declare a security handler.");
            handler=name;
        }
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>ISO 32000-2, 7.6.7. Create a public cover sheet with one
        /// associated encrypted PDF. The handler name is read from the active
        /// Encrypt dictionary. Its declaration is not proof of encryption.
        /// The complete input, including prior saves and possible clear data,
        /// is embedded verbatim. Only use payloads intended for distribution.
        /// Supply only an independent public alias, never a transformation
        /// of the original file name. Without an alias the writer uses a
        /// neutral name. The optional version describes the handler.
        /// Both streams remain open. Use WriteEncryptedPayloadWrapperWithOrigin
        /// for a source filename hidden by a buffer or transport stream.</summary>
        public static void WriteEncryptedPayloadWrapper(Stream destination,Stream encryptedPdf,
            string? fileName=null,string? handlerVersion=null,CancellationToken cancellationToken=default) =>
            WritePayloadCore(destination,encryptedPdf,null,fileName,handlerVersion,cancellationToken);

        /// <summary>Write a wrapper with explicit private source information.
        /// Declare the original basename even when data reached this stream
        /// through a buffer, a pipe or a renamed file. Use Nameless only for
        /// a payload that never had a filename. The writer checks both this
        /// declaration and an observable input filename. The alias, handler
        /// and version are public. Choose them independently of the source.
        /// As with WriteEncryptedPayloadWrapper, the entire payload including
        /// earlier revisions and any cleartext is embedded unchanged.</summary>
        public static void WriteEncryptedPayloadWrapperWithOrigin(Stream destination,Stream encryptedPdf,
            PdfPayloadSourceName origin,string? fileName=null,string? handlerVersion=null,
            CancellationToken cancellationToken=default)
        {
            ArgumentNullException.ThrowIfNull(origin);
            WritePayloadCore(destination,encryptedPdf,origin,fileName,handlerVersion,cancellationToken);
        }

        static void WritePayloadCore(Stream destination,Stream encryptedPdf,PdfPayloadSourceName? origin,
            string? fileName,string? handlerVersion,CancellationToken cancellationToken,
            Action<ReadOnlyMemory<byte>>? recordIndependent=null)
        {
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(encryptedPdf);
            if (!destination.CanWrite || ReferenceEquals(destination,encryptedPdf) ||
                destination.CanSeek && (destination.Length!=0 || destination.Position!=0))
                throw new ArgumentException("Expected an empty, writable PDF output.",nameof(destination));
            if (!encryptedPdf.CanRead) throw new ArgumentException("Expected a readable PDF payload.",nameof(encryptedPdf));
            bool automatic=fileName==null;
            var names=new PayloadNames(encryptedPdf,origin);
            fileName=recordIndependent==null ? names.Choose(fileName) : names.Independent();
            if (handlerVersion!=null && (handlerVersion.Length is 0 or >127 ||
                handlerVersion.Split('.') is not [string major,string minor] || major.Length==0 || minor.Length==0 ||
                !major.All(char.IsAsciiDigit) || !minor.All(char.IsAsciiDigit)))
                throw new ArgumentException("Expected the security handler version as two digit groups.",nameof(handlerVersion));
            cancellationToken.ThrowIfCancellationRequested();
            const int limit=PdfFile.Limit-262144;
            byte[] data;
            if (encryptedPdf.CanSeek)
            {
                long n=encryptedPdf.Length-encryptedPdf.Position;
                if (n is <1 or >limit) throw new InvalidDataException("PDF payload size limit.");
                data=new byte[(int)n];
                for (int i=0;i<data.Length;i+=65536)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    encryptedPdf.ReadExactly(data.AsSpan(i,Math.Min(65536,data.Length-i)));
                }
            }
            else
            {
                using var buffer=new MemoryStream();
                byte[] chunk=new byte[65536];
                int n;
                while ((n=encryptedPdf.Read(chunk))!=0)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (buffer.Length+n>limit) throw new InvalidDataException("PDF payload size limit.");
                    buffer.Write(chunk,0,n);
                }
                data=buffer.ToArray();
            }

            string handler=PdfFile.DeclaredHandler(data);
            cancellationToken.ThrowIfCancellationRequested();
            var plan=new ObjectPlan(1);
            var ep=new Dict { ["Type"]="EncryptedPayload",["Subtype"]=handler };
            if (handlerVersion!=null) ep["Version"]=handlerVersion;
            byte[] key=PdfFile.TextBytes(fileName);
            byte[] fallback=recordIndependent==null ? Encoding.ASCII.GetBytes(names.Fallback(fileName,automatic,handler)) : key;
            var stamp=DateTime.UtcNow.ToString("'D:'yyyyMMddHHmmss'Z'",CultureInfo.InvariantCulture);
            var stream=plan.Add(new Dict
            {
                ["Type"]="EmbeddedFile",["Subtype"]="application/pdf",Stream=data,
                ["Params"]=new Dict
                {
                    ["Size"]=data.Length,["ModDate"]=PdfFile.TextBytes(stamp),
                    ["CheckSum"]=MD5.HashData(data) // Table 45 accidental corruption check only.
                }
            });
            var spec=plan.Add(new Dict
            {
                ["Type"]="Filespec",["F"]=fallback,["UF"]=key,["Desc"]=PdfFile.TextBytes("Encrypted PDF document"),
                ["AFRelationship"]="EncryptedPayload",["EP"]=ep,
                ["EF"]=new Dict { ["F"]=stream,["UF"]=stream }
            });
            var directory=new Dict { ["Type"]="Pages",["Count"]=1 };
            var tree=plan.Add(directory);
            var cover=plan.Add(new Dict { Stream=PayloadCover(handler,handlerVersion) });
            var face=PayloadFace(plan);
            var page=plan.Add(new Dict
            {
                ["Type"]="Page",["Parent"]=tree,["MediaBox"]=new object[] { 0,0,612,792 },
                ["Resources"]=new Dict { ["Font"]=new Dict { ["F"]=face } },["Contents"]=cover
            });
            directory["Kids"]=new object[] { page };
            var root=plan.Add(new Dict
            {
                ["Type"]="Catalog",["Pages"]=tree,["Lang"]=PdfFile.TextBytes("en"),
                ["Names"]=new Dict { ["EmbeddedFiles"]=new Dict { ["Names"]=new object[] { key,spec } } },
                ["AF"]=new object[] { spec },
                ["Collection"]=new Dict { ["Type"]="Collection",["View"]="H",["D"]=key }
            });
            WriteStandalone(destination,plan,root,"2.0",null,cancellationToken,recordIndependent);
        }

        // Use the unmodified Roboto Regular face already distributed with the
        // editor. Descriptor coordinates are in thousandths of its 2048-unit em.
        // The cover uses only printable ASCII (the handler is a PDF name).
        static Reference PayloadFace(ObjectPlan plan)
        {
            using var source=typeof(PdfDocument).Assembly.GetManifestResourceStream("PdfRoboto.ttf")
                ?? throw new InvalidDataException("Missing PDF cover font.");
            byte[] data=new byte[checked((int)source.Length)];
            source.ReadExactly(data);
            using var face=new Text.FontData(data,"Roboto-Regular.ttf","Roboto");
            string baseName=PdfTrueTypeName.Choose(data);
            var descriptor=plan.Add(new Dict
            {
                ["Type"]="FontDescriptor",["FontName"]=baseName,["Flags"]=32,
                ["FontBBox"]=new object[] { -738,-271,1149,1057 },["ItalicAngle"]=0,
                ["Ascent"]=750,["Descent"]=-250,["CapHeight"]=711,["XHeight"]=528,["StemV"]=86,
                ["FontFile2"]=plan.Add(new Dict
                {
                    ["Length1"]=data.Length,["Filter"]="FlateDecode",Stream=PdfFile.Deflated(data)
                })
            });
            var widths=Enumerable.Range(32,95).Select(c=>
                (object)(1000d*face.GlyphAdvance(face.GlyphFor(c))/face.UnitsPerEm)).ToArray();
            return plan.Add(new Dict
            {
                ["Type"]="Font",["Subtype"]="TrueType",["BaseFont"]=baseName,
                ["Encoding"]="WinAnsiEncoding",["FirstChar"]=32,["LastChar"]=126,
                ["FontDescriptor"]=descriptor,["Widths"]=plan.Add(widths)
            });
        }

        static byte[] PayloadCover(string handler,string? version)
        {
            var commands=new StringBuilder("q\n0.02 0.39 0.40 rg 60 680 48 5 re f\n");
            void Line(int top,int size,string value)
            {
                string hex=Convert.ToHexString(Encoding.ASCII.GetBytes(value));
                commands.Append(CultureInfo.InvariantCulture,$"BT /F {size} Tf 60 {top} Td <{hex}> Tj ET\n");
            }
            commands.Append("0.07 0.14 0.22 rg\n");
            Line(624,30,"Encrypted PDF attachment");
            Line(574,14,"Open the attachment in a trusted PDF reader that supports the");
            Line(552,14,"security handler named below. You may need a password or a");
            Line(530,14,"personal certificate from the sender.");
            commands.Append("0.02 0.39 0.40 rg\n");
            Line(452,11,"SECURITY HANDLER DECLARED BY THE ATTACHMENT");
            commands.Append("0.07 0.14 0.22 rg\n");
            int y=420;
            // Keep even escaped octets and punctuation in text operands only.
            string label=PdfFile.PdfName(handler);
            foreach (var group in label.Chunk(38))
            {
                Line(y,12,new string(group));
                y-=18;
            }
            if (version!=null)
                foreach (var group in ("Version "+version).Chunk(38))
                {
                    Line(y,12,new string(group));
                    y-=18;
                }
            Line(100,12,"If you cannot open the attachment, ask the sender for help.");
            commands.Append("Q\n");
            return Encoding.ASCII.GetBytes(commands.ToString());
        }
    }
}
