using System.Security.Cryptography;

namespace FreeSlate.Pdf;

static class ClearAttachmentTransfer
{
    internal static void Check(Stream source,Stream? destination,long maximum,CancellationToken token)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentOutOfRangeException.ThrowIfNegative(maximum);
        token.ThrowIfCancellationRequested();
        if (!source.CanRead) throw new ArgumentException("Expected a readable source.",nameof(source));
        if (destination==null) return;
        if (!destination.CanSeek || !destination.CanWrite || ReferenceEquals(source,destination) ||
            destination.Position!=0 || destination.Length!=0)
            throw new ArgumentException("Expected a separate empty seekable destination.",nameof(destination));
        destination.SetLength(0); // Require rollback support before writing any data.
    }

    internal static void Rewind(Stream output)
    {
        output.SetLength(0);
        output.Position=0;
    }

    static InvalidDataException OverBudget()=>new("Attachment exceeds the requested byte limit.");

    // A known interval stops exactly before the stream delimiter. A pipe
    // gets one additional byte of lookahead to distinguish EOF at the limit.
    internal static long Transfer(Stream input,Stream output,long maximum,bool exact,CancellationToken token)
    {
        var block=new byte[65536];
        long copied=0;
        for (;;)
        {
            token.ThrowIfCancellationRequested();
            long remaining=maximum-copied;
            if (remaining==0 && exact) return copied;
            int request=remaining>=block.Length ? block.Length : (int)remaining+(exact ? 0 : 1);
            int read=input.Read(block,0,request);
            token.ThrowIfCancellationRequested();
            if (read==0)
            {
                if (exact) throw new EndOfStreamException();
                return copied;
            }
            if (read>remaining) throw OverBudget();
            output.Write(block,0,read);
            copied+=read;
        }
    }

    internal static PdfUnencryptedAttachment Write(Stream destination,Stream attachment,string fileName,
        DateTimeOffset modified,string mediaType,string version,long maximumBytes,CancellationToken token)
    {
        ArgumentNullException.ThrowIfNull(destination);
        Check(attachment,destination,maximumBytes,token);
        if (!ClearAttachmentFrame.ValidName(fileName))
            throw new ArgumentException("Expected a public basename without a path.",nameof(fileName));
        if (!ClearAttachmentFrame.ValidMedia(mediaType))
            throw new ArgumentException("Expected a media type and subtype.",nameof(mediaType));
        if (version is not ("1.7" or "2.0")) throw new ArgumentException("Expected PDF 1.7 or 2.0.",nameof(version));
        long start=attachment.CanSeek ? attachment.Position : 0;
        long expected=attachment.CanSeek ? attachment.Length-start : maximumBytes;
        if (expected<0 || expected>maximumBytes) throw OverBudget();

        modified=DateTimeOffset.FromUnixTimeSeconds(modified.ToUnixTimeSeconds());
        var frame=new ClearAttachmentFrame(new(fileName,mediaType,modified,0,version));
        try
        {
            destination.Write(frame.Prefix);
            long count=Transfer(attachment,destination,expected,attachment.CanSeek,token);
            if (attachment.CanSeek && attachment.Length-start!=count)
                throw new IOException("The attachment length changed during the copy.");
            destination.Write(frame.Suffix(count,RandomNumberGenerator.GetBytes(16),out _));
            long end=destination.Position;
            destination.Position=frame.SizePosition;
            destination.Write(ClearAttachmentFrame.SizeBytes(count));
            destination.Position=end;
            token.ThrowIfCancellationRequested();
            return frame.Info with { Length=count };
        }
        catch
        {
            Rewind(destination);
            throw;
        }
    }

    internal static PdfUnencryptedAttachment Read(Stream source,Stream? destination,long maximumBytes,
        CancellationToken token)
    {
        Check(source,destination,maximumBytes,token);
        if (!source.CanSeek) throw new ArgumentException("Expected a seekable attachment PDF.",nameof(source));
        long start=source.Position;
        try
        {
            try
            {
                var frame=ClearAttachmentFrame.Verify(source,start,token);
                if (frame.Info.Length>maximumBytes) throw OverBudget();
                if (destination!=null)
                {
                    source.Position=checked(start+frame.Prefix.Length);
                    Transfer(source,destination,frame.Info.Length,true,token);
                }
                return frame.Info;
            }
            finally { source.Position=start; }
        }
        catch
        {
            if (destination!=null) Rewind(destination);
            throw;
        }
    }
}
