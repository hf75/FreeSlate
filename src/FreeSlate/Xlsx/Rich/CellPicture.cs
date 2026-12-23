using FreeSlate.Html;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx;

/// <summary>How a picture from the web fills its cell: the sizing of the function IMAGE.</summary>
public enum PictureSizing
{
    /// <summary>As large as the cell lets it be, with its proportions.</summary>
    Fit,
    /// <summary>As large as the cell, whatever its proportions are.</summary>
    Fill,
    /// <summary>In its own size, cut where the cell ends.</summary>
    Original,
    /// <summary>In a height and width given for it, cut where the cell ends.</summary>
    Custom,
}

/// <summary>A picture in a cell: one the workbook keeps, or one from the web.</summary>
public sealed class CellPicture
{
    readonly OpcPackage? package;
    byte[]? bytes;

    internal CellPicture(OpcPackage? package, string? part, byte[]? bytes)
    {
        this.package = package;
        Part = part;
        this.bytes = bytes;
    }

    /// <summary>The part the picture is kept in, null for one a program gave or none.</summary>
    internal string? Part { get; }

    internal OpcPackage? Package => package;

    /// <summary>Where the picture is on the web; null for one the workbook keeps.</summary>
    public string? Address { get; internal init; }

    /// <summary>What a screen reader says in the picture's place; empty for nothing.</summary>
    public string Description { get; internal init; } = "";

    /// <summary>How the picture fills its cell; one the workbook keeps is fitted into it.</summary>
    public PictureSizing Sizing { get; internal init; }

    /// <summary>The height of a picture with a size of its own (<see cref="PictureSizing.Custom"/>), in pixels at 100 percent; null for one that follows from its width.</summary>
    public double? Height { get; internal init; }

    /// <summary>The width of a picture with a size of its own, in pixels at 100 percent; null for one that follows from its height.</summary>
    public double? Width { get; internal init; }

    /// <summary>
    /// The picture's file (PNG, JPEG, GIF, SVG and others); null for a picture from the web the workbook does not keep
    /// and nobody fetched (see Workbook.PictureSource).
    /// </summary>
    public byte[]? Data => bytes ??= Part != null && package?.Exists(Part) == true ? package.ReadBytes(Part) : null;

    /// <summary>The picture's own size in pixels at 96 to the inch; nothing where it is none the engine can read.</summary>
    internal (double Width, double Height) Size => size ??= Data is { } data ? ImageInfo.Size(data) : default;

    (double, double)? size;

    /// <summary>
    /// Whether two pictures are the same: the same file or address, shown in the same way and described alike, letters in
    /// either case (measured: UNIQUE tells pictures with different alternative texts apart, but not "a" and "A").
    /// </summary>
    internal bool Same(CellPicture? other)
    {
        if (ReferenceEquals(this, other))
            return true;
        if (other == null || Address != other.Address || !Description.Equals(other.Description, StringComparison.OrdinalIgnoreCase) || Sizing != other.Sizing || Height != other.Height || Width != other.Width)
            return false;
        if (Address != null)
            return true;
        if (Part != null && Part == other.Part && ReferenceEquals(package, other.package))
            return true;
        return (Data, other.Data) switch { (null, null) => true, ({ } a, { } b) => a.AsSpan().SequenceEqual(b), _ => false };
    }

    internal int Hash() => HashCode.Combine(Address, Description.GetHashCode(StringComparison.OrdinalIgnoreCase), Sizing, Height, Width, Address == null ? Data?.Length ?? 0 : 0);
}
