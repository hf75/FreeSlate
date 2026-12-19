namespace FreeSlate.Pdf;

sealed partial class PdfSfnt
{
    // GID zero denotes .notdef, including when a subset omits glyph names
    // altogether (no post table or version 3). Detect explicit contradictions
    // in version 2 indices and the signed Macintosh offsets of version 2.5.
    static bool ConflictingNotdef(ReadOnlySpan<byte> post)
    {
        if (post.Length < 34 || U16(post,32)==0) return false;
        int format=I32(post,0);
        if (format==0x25000) return post.Length>34 && post[34]!=0;
        if (format!=0x20000 || post.Length<36) return false;
        int name=U16(post,34);
        if (name<258) return name != 0;
        int p=34+U16(post,32)*2;
        for (int i=258; i<=name; i++)
        {
            if (p>=post.Length) return false;
            int length=post[p++];
            if (length>post.Length-p) return false;
            if (i==name) return !post.Slice(p,length).SequenceEqual(".notdef"u8);
            p+=length;
        }
        return false;
    }
}
