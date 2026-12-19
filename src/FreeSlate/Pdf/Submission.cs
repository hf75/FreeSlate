using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

[Flags]
public enum PdfSubmissionFlags
{
    None = 0, Exclude = 1, IncludeNoValueFields = 2, Html = 4, Get = 8, SubmitCoordinates = 16,
    Xfdf = 32, IncludeAppendSaves = 64, IncludeAnnotations = 128, SubmitPdf = 256,
    CanonicalFormat = 512, ExcludeNonUserAnnotations = 1024, ExcludeFile = 2048, EmbedForm = 8192
}

public sealed record PdfFormPoint(string Field,double X,double Y);
public sealed record PdfFormUpload(string Name,ReadOnlyMemory<byte> Bytes);
public sealed record PdfSubmissionOptions
{
    public PdfSubmissionFlags Flags { get; init; }
    public IReadOnlyList<string>? Fields { get; init; }
    public string? FileName { get; init; }
    public string? UserName { get; init; }
    public string? CharSet { get; init; }
    public PdfFormPoint? Click { get; init; }
    public IReadOnlyDictionary<string,DateTimeOffset>? Dates { get; init; }
    public IReadOnlyDictionary<string,PdfFormUpload>? Uploads { get; init; }
}

/// <summary>Bytes and requested method for a caller-authorised submission.
/// Only form-urlencoded data are prepared as a query component. A complete
/// PDF or XML body is returned in its original binary representation even
/// for GET. The caller must decide if a transport is suitable and safe.
/// No connection is opened.</summary>
public sealed record PdfSubmission(string Method,string MediaType,ReadOnlyMemory<byte> Data);

public sealed partial class PdfDocument
{
    sealed record SentField(PdfFormField Field,string[] Values,bool Push,PdfFormUpload? Upload);

    /// <summary>Write a stand-alone data-only FDF, omitting active content,
    /// push-buttons, signatures, passwords and fields with NoExport.</summary>
    public void WriteFdf(Stream output)
    {
        CheckNewOutput(output);
        CheckExtraction();
        var options = new PdfSubmissionOptions { Flags = PdfSubmissionFlags.IncludeNoValueFields };
        output.Write(FdfBytes(options,SubmittedFields(options,true)));
    }

    /// <summary>Prepare an approved action. Options can supply a file name,
    /// a user identity for annotation filtering and explicitly supplied data.</summary>
    public PdfSubmission PrepareSubmission(PdfActionRequest request,PdfSubmissionOptions? supplied = null) =>
        PrepareSubmission(SubmissionOptions(request,supplied));

    internal static PdfSubmissionOptions SubmissionOptions(PdfActionRequest request,PdfSubmissionOptions? supplied)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (request.Action.Type != "SubmitForm") throw new ArgumentException("Expected a PDF submit-form action.");
        return (supplied ?? new()) with
        {
            Flags = (PdfSubmissionFlags)request.Flags,
            Fields = request.FieldsSpecified ? request.Fields : null,
            CharSet = request.CharSet ?? supplied?.CharSet,
            Click = request.Click ?? supplied?.Click
        };
    }

    public PdfSubmission PrepareSubmission(PdfSubmissionOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        CheckExtraction();
        if (!PdfFile.SubmitFlags((int)options.Flags)) throw new ArgumentException("Invalid PDF submission flags.");
        var flags = options.Flags;
        string method = flags.HasFlag(PdfSubmissionFlags.Get) ? "GET" : "POST";
        if (flags.HasFlag(PdfSubmissionFlags.SubmitPdf)) return new(method,"application/pdf",SubmissionCopy());
        var fields = SubmittedFields(options,false);
        if (flags.HasFlag(PdfSubmissionFlags.Xfdf))
        {
            using var buffer = new MemoryStream();
            WriteXfdf(buffer,fields.Select(f => f.Field with { Values = f.Values }));
            return new(method,"application/xfdf",buffer.ToArray());
        }
        if (flags.HasFlag(PdfSubmissionFlags.Html)) return FormHtml(options,fields);
        return FdfSubmission(FdfBytes(options,fields));
    }

    PdfSubmission FdfSubmission(byte[] data) =>
        new("POST",Version=="2.0" ? PdfFdfDocument.MediaType : PdfFdfDocument.LegacyMediaType,data);

    byte[] SubmissionCopy()
    {
        if (fieldChanges.Count == 0) return file.Original.ToArray();
        using var buffer = new MemoryStream();
        WriteFormRevision(buffer);
        return buffer.ToArray();
    }

    List<SentField> SubmittedFields(PdfSubmissionOptions options,bool standalone)
    {
        var flags = options.Flags;
        if (options.Fields?.Count > 65536) throw new ArgumentException("Excessive PDF field selection.");
        var selection = options.Fields?.ToHashSet(StringComparer.Ordinal);
        var lengths = selection?.Select(key=>key.Length).ToHashSet();
        long searchBudget = 32_000_000;
        bool Included(string name)
        {
            if (selection == null) return true;
            if (name.Length > 65_536) throw new InvalidDataException("PDF field name limit.");
            bool match = selection.Contains(name);
            for (int p = name.IndexOf('.'); !match && p >= 0; p = name.IndexOf('.',p+1))
            {
                if (!lengths!.Contains(p)) continue;
                if ((searchBudget -= p + 1L) < 0) throw new InvalidDataException("PDF field search limit.");
                match = selection.Contains(name[..p]);
            }
            return match != flags.HasFlag(PdfSubmissionFlags.Exclude);
        }
        var result = new List<SentField>();
        long remaining = 32_000_000;
        foreach (var f in Fields)
        {
            if (string.IsNullOrEmpty(f.Name) || !Included(f.Name) || (f.Flags & 4) != 0 ||
                IsPassword(f) || xfaByName.GetValueOrDefault(f.Name)?.Private == true || f.Type == "Sig") continue;
            bool push = f.Type == "Btn" && (f.Flags & (1 << 16)) != 0;
            if (push && (selection == null || flags.HasFlag(PdfSubmissionFlags.Html) || flags.HasFlag(PdfSubmissionFlags.Xfdf))) continue;
            bool fileControl = f.Type == "Tx" && (f.Flags & (1 << 20)) != 0;
            // FileSelect is not an XML transport. A normal data-only export
            // also has no consent to send the bytes or the source path.
            if (fileControl && (standalone || flags.HasFlag(PdfSubmissionFlags.Xfdf))) continue;
            var supplied = fileControl && options.Uploads?.ContainsKey(f.Name) == true;
            var values = f.Values.ToArray();
            // A selected button may export the literal string "Off". Only
            // the stored appearance state (or the explicit edit) decides.
            if (!standalone && !push && !supplied && (f.Flags & 2) != 0 &&
                (f.Type == "Btn" ? f.SelectedIndices.Count == 0 : values.Length == 0 || values.All(string.IsNullOrEmpty)))
                throw new InvalidOperationException("Missing required PDF form field.");
            if (!push && !supplied && values.Length == 0 && !flags.HasFlag(PdfSubmissionFlags.IncludeNoValueFields)) continue;
            if (flags.HasFlag(PdfSubmissionFlags.CanonicalFormat) && options.Dates?.TryGetValue(f.Name,out var time) == true)
                values = [time.UtcDateTime.ToString("'D:'yyyyMMddHHmmss'Z'",CultureInfo.InvariantCulture)];
            PdfFormUpload? upload = null;
            if (fileControl && (supplied || values.Any(v => v.Length != 0)))
            {
                if (options.Uploads?.TryGetValue(f.Name,out upload) != true || upload == null ||
                    string.IsNullOrWhiteSpace(upload.Name) || upload.Name is "." or ".." ||
                    upload.Name.Length > 256 || upload.Name.AsSpan().ContainsAny("/\\:\"\n\r\0") || upload.Name.Any(char.IsControl))
                    throw new InvalidOperationException("FileSelect needs caller-supplied bytes and a safe display name.");
                if (flags.HasFlag(PdfSubmissionFlags.Get))
                    throw new InvalidOperationException("File contents require POST.");
                values = [upload.Name];
            }
            if ((remaining -= f.Name.Length+values.Sum(v => (long)v.Length+1)+(upload?.Bytes.Length ?? 0)) < 0 ||
                result.Count >= 65536) throw new InvalidDataException("PDF form submission limit.");
            result.Add(new(f,values,push,upload));
        }
        return result;
    }

    PdfSubmission FormHtml(PdfSubmissionOptions options,List<SentField> fields)
    {
        var encoding = (options.CharSet ?? "utf-8").ToLowerInvariant() switch
        {
            "utf-8" or "utf_8" => new UTF8Encoding(false,true),
            "utf-16" or "utf_16" => new UnicodeEncoding(true,false,true),
            "shift-jis" or "shift_jis" => PdfFdfDocument.Legacy(932),
            "bigfive" or "big5" => PdfFdfDocument.Legacy(950),
            "gbk" => PdfFdfDocument.Legacy(936), "uhc" => PdfFdfDocument.Legacy(949),
            _ => throw new ArgumentException("Unsupported PDF form character set.")
        };
        var pairs = new List<(string Name,string? Value,PdfFormUpload? File)>();
        foreach (var f in fields)
        {
            string key = f.Field.MappingName ?? f.Field.Name;
            if (f.Values.Length == 0) pairs.Add((key,null,null));
            foreach (var value in f.Values) pairs.Add((key,value.ReplaceLineEndings("\r\n"),f.Upload));
        }
        if (options.Flags.HasFlag(PdfSubmissionFlags.SubmitCoordinates) && options.Click is { } pos)
        {
            var field = Binding(pos.Field).Field;
            string name = field.MappingName ?? field.Name;
            string prefix = name == " " ? "" : name+".";
            if (!double.IsFinite(pos.X+pos.Y)) throw new ArgumentException("Invalid form pointer.");
            pairs.Add((prefix+"x",PdfFile.NumberText(pos.X),null));
            pairs.Add((prefix+"y",PdfFile.NumberText(pos.Y),null));
        }
        using var buffer = new MemoryStream();
        void Bytes(ReadOnlySpan<byte> data)
        {
            if (buffer.Length+data.Length > PdfFile.Limit) throw new InvalidDataException("PDF form submission limit.");
            buffer.Write(data);
        }
        if (fields.Any(f => f.Upload != null))
        {
            string boundary = "FreeSlate"+Guid.NewGuid().ToString("N");
            foreach (var (name,value,file) in pairs)
            {
                var safe = name.Replace("\"","%22").Replace("\r","%0D").Replace("\n","%0A");
                string header = $"--{boundary}\r\nContent-Disposition: form-data; name=\"{safe}\"";
                if (file != null) header += $"; filename=\"{file.Name}\"\r\nContent-Type: application/octet-stream";
                Bytes(Encoding.UTF8.GetBytes(header+"\r\n\r\n"));
                if (file != null) Bytes(file.Bytes.Span);
                else Bytes(encoding.GetBytes(value ?? ""));
                Bytes("\r\n"u8);
            }
            Bytes(Encoding.ASCII.GetBytes($"--{boundary}--\r\n"));
            return new("POST","multipart/form-data; boundary="+boundary,buffer.ToArray());
        }
        void Encode(string text)
        {
            const string Hex = "0123456789ABCDEF";
            foreach (byte value in encoding.GetBytes(text))
            {
                if (buffer.Length > PdfFile.Limit-4) throw new InvalidDataException("PDF form submission limit.");
                if (value == 32) buffer.WriteByte((byte)'+');
                else if (char.IsAsciiLetterOrDigit((char)value) || (char)value is '.' or '-' or '_' or '*') buffer.WriteByte(value);
                else
                {
                    buffer.WriteByte(37);
                    buffer.WriteByte((byte)Hex[value>>4]);
                    buffer.WriteByte((byte)Hex[value&15]);
                }
            }
        }
        for (int i = 0; i < pairs.Count; i++)
        {
            var (key,value,_) = pairs[i];
            if (i != 0) buffer.WriteByte(38);
            Encode(key);
            if (value != null) { buffer.WriteByte(61); Encode(value); }
        }
        return new(options.Flags.HasFlag(PdfSubmissionFlags.Get) ? "GET" : "POST",
            "application/x-www-form-urlencoded",buffer.ToArray());
    }
}
