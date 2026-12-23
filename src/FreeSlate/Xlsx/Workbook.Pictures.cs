using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>The most results of IMAGE kept for the formulas that ask for the same again.</summary>
    const int MostImages = 4096;

    Func<string, byte[]?>? pictureSource;

    /// <summary>What the source answered for an address: the picture's file, null where there is none.</summary>
    Dictionary<string, byte[]?>? fetched;

    /// <summary>The results of IMAGE by all that makes them: formulas that say the same show one value, as in Excel's files.</summary>
    Dictionary<(string Address, string Description, PictureSizing Sizing, double? Height, double? Width), RichValue>? images;

    /// <summary>Whether a picture was not there yet: the next calculation asks for it again.</summary>
    bool awaited;

    /// <summary>
    /// How formulas get pictures from the web: the function IMAGE asks it for the address it is given (https://…), once for
    /// each address, and shows the picture whose file it answers with (PNG, JPEG, GIF, BMP, TIFF, WebP). An empty answer says
    /// that there is no picture (the cell shows #VALUE!), null that it is not there yet: the cell shows #BUSY! as in Excel,
    /// and the next calculation asks again, so that a program that must not wait can load it meanwhile. The engine itself
    /// fetches nothing: a picture the workbook's file keeps is shown without asking, as Excel does it, and without a source
    /// all others are #CONNECT!. Addresses that begin with http:// are #BLOCKED! in any case.
    /// </summary>
    public Func<string, byte[]?>? PictureSource
    {
        get => pictureSource;
        set
        {
            (pictureSource, fetched, images, awaited) = (value, null, null, false);
            Edited();
        }
    }

    /// <summary>What IMAGE makes of an address: a picture, #BUSY!, or the error Excel shows where there is none.</summary>
    internal Value Image(string address, string description, PictureSizing sizing, double? height, double? width)
    {
        // An address with blanks around it is another one than that of the picture the file keeps, but fetched without them (measured).
        var asked = address.Trim();
        if (asked.StartsWith("http:", StringComparison.OrdinalIgnoreCase))
            return Value.Of(RichMaker.Blocked);
        if (!asked.StartsWith("https:", StringComparison.OrdinalIgnoreCase) || asked.AsSpan(6).Trim('/').IsEmpty)
            return Value.Of(RichMaker.NoPicture);
        if (images != null && images.TryGetValue((address, description, sizing, height, width), out var had))
            return Value.Of(had);
        var kept = Metadata.WebPicture(address);
        byte[]? file = null;
        if (kept == null)
        {
            if (pictureSource == null)
                return Value.Fail(CellError.Connect);
            if (fetched == null || !fetched.TryGetValue(asked, out file))
            {
                try
                {
                    file = pictureSource(asked);
                }
                catch (Exception)
                {
                    // What goes wrong with the program's fetching is no end of the calculation: there is no picture then.
                    file = [];
                }
                if (file == null)
                {
                    awaited = true;
                    return Value.Fail(CellError.Busy);
                }
                if (!CellPicture.IsPicture(file))
                    file = null;
                (fetched ??= new Dictionary<string, byte[]?>(StringComparer.Ordinal))[asked] = file;
            }
            if (file == null)
                return Value.Of(RichMaker.NoPicture);
        }
        var made = RichMaker.FromWeb(new CellPicture(kept?.Package, kept?.Part, file) { Address = asked, Description = description, Sizing = sizing, Height = height, Width = width }, RichMaker.ByFormula);
        if (images is { Count: >= MostImages })
            images = null;
        (images ??= [])[(address, description, sizing, height, width)] = made;
        return Value.Of(made);
    }
}
