using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx;

// Pictures in cells: put in, described, laid over the cells as objects and put back into them.
public sealed partial class Worksheet
{
    /// <summary>How far right of and below the one before each further picture of a column is laid over the cells, in EMU (measured).</summary>
    const long PictureStep = 150000;

    /// <summary>The first cell of merged ones, else the cell itself, for a command that changes its content.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected and the cell locked.</exception>
    CellRef Reached(int row, int column)
    {
        Check(row, column);
        RangeEditor.Ready(this);
        var cell = MergedRange(row, column) is { } merged ? merged.First : new CellRef(row, column);
        return CanEdit(cell.Row, cell.Column) ? cell : throw new InvalidOperationException(Refusals.Protected);
    }

    /// <summary>
    /// Puts a picture into a cell in place of what it holds, as Excel's Insert, Pictures, Place in Cell does
    /// (Range.InsertPictureInCell): the bytes of a PNG, JPEG, GIF, BMP or TIFF file. The cell shows it as large as it has room,
    /// with its proportions, where its alignment says; it goes with the cell wherever that is copied, sorted or moved.
    /// </summary>
    /// <param name="description">What a screen reader says in the picture's place, and what the cell is sorted and searched by.</param>
    /// <exception cref="ArgumentException">The bytes are no picture Excel puts into cells.</exception>
    /// <exception cref="InvalidOperationException">The sheet is protected and the cell locked.</exception>
    public void InsertPictureInCell(int row, int column, byte[] picture, string description = "")
    {
        var value = CellValue.From(Xlsx.RichValue.FromPicture(picture, description));
        this[Reached(row, column)] = value;
    }

    /// <summary>Puts a picture into a cell given by its name ("B2").</summary>
    public void InsertPictureInCell(string cell, byte[] picture, string description = "")
    {
        var place = CellRef.Parse(cell);
        InsertPictureInCell(place.Row, place.Column, picture, description);
    }

    /// <summary>
    /// Says what a screen reader reads for the picture in a cell (Range.UpdatePictureInCellAlternativeText). As in Excel only a
    /// picture the workbook keeps takes one: the text of a picture from the web is that of the formula IMAGE (measured).
    /// </summary>
    /// <exception cref="InvalidOperationException">The cell has no such picture, or it is locked and the sheet protected.</exception>
    public void SetPictureDescription(int row, int column, string description)
    {
        ArgumentNullException.ThrowIfNull(description);
        var cell = Reached(row, column);
        if (this[cell].Rich is not { Kind: RichKind.Picture, Picture: { } picture } || HasFormula(cell.Row, cell.Column))
            throw new InvalidOperationException("The cell holds no picture that could be described.");
        this[cell] = CellValue.From(RichMaker.FromFile(picture.Described(description)));
    }

    /// <summary>Says what a screen reader reads for the picture in a cell given by its name.</summary>
    public void SetPictureDescription(string cell, string description)
    {
        var place = CellRef.Parse(cell);
        SetPictureDescription(place.Row, place.Column, description);
    }

    /// <summary>
    /// Puts a picture that lies on the sheet into the cell below its upper left corner, in place of what the cell holds, as
    /// Excel's Place in Cell does (Shape.PlacePictureInCell): the cell gets the picture's file with its description, and the
    /// object is gone.
    /// </summary>
    /// <returns>The cell; null for an object that is no picture, to which nothing happens, as in Excel.</returns>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public CellRef? PlacePictureInCell(SheetDrawing drawing)
    {
        ArgumentNullException.ThrowIfNull(drawing);
        if (!ReferenceEquals(drawing.Sheet, this))
            throw new ArgumentException("The object lies on another sheet.", nameof(drawing));
        if (drawing.Kind != DrawingKind.Picture || drawing.Picture is not { } file || !CellPicture.IsPicture(file))
            return null;
        Drawable();
        var below = drawing.Cells;
        var cell = Reached(below.Row, below.Column);
        this[cell] = CellValue.From(Xlsx.RichValue.FromPicture(file, drawing.Description));
        drawing.Delete();
        return cell;
    }

    /// <summary>
    /// Takes the pictures of a range out of their cells and lays them over them as objects, as Excel's Place over Cells does
    /// (Range.PlacePictureOverCells): each in the size its file has, with its description, moving with the cells but not
    /// sizing. The first picture of a column begins at the corner of the range's first cell there, each further one
    /// 150,000 EMU (some 12 points) right of and below the one before. The cells are empty then, also those with the function
    /// IMAGE. Cells without a picture stay as they are.
    /// </summary>
    /// <param name="asReference">
    /// Whether the pictures stay in the cells and the objects refer to them, as Excel's Create Reference does: Excel shows in the
    /// object whatever picture the cell has. The engine keeps the reference, which follows edits as a formula does, and
    /// draws the picture the cell had.
    /// </param>
    /// <returns>The objects, the later over the earlier.</returns>
    /// <exception cref="InvalidOperationException">The sheet is protected, or a picture is not there: one from the web nobody fetched.</exception>
    public IReadOnlyList<SheetDrawing> PlacePicturesOverCells(RangeRef range, bool asReference = false)
    {
        RangeEditor.Ready(this);
        Drawable();
        Checked(range);
        var found = new List<(CellRef Cell, int Nth, CellPicture Picture, byte[] File, (double Width, double Height) Size)>();
        for (var column = range.Column; column <= range.LastColumn; column++)
        {
            var nth = 0;
            for (var row = range.Row; row <= Math.Min(range.LastRow, Cells.RowCount - 1); row++)
            {
                if (this[row, column].Rich?.Picture is not { } picture)
                    continue;
                if (picture.Data is not { } file || DrawingMarkup.PictureType(file) == null)
                    throw new InvalidOperationException("The picture of a cell is not there.");
                if (!asReference && !CanEdit(row, column))
                    throw new InvalidOperationException(Refusals.Protected);
                found.Add((new CellRef(row, column), nth++, picture, file, PictureSize(file)));
            }
        }
        if (!asReference)
        {
            foreach (var picture in found)
                CheckTied(new RangeRef(picture.Cell));
        }
        var laid = new List<SheetDrawing>();
        var geometry = new DrawingEdits.Geometry(this);
        foreach (var (cell, nth, picture, file, size) in found)
        {
            var (x, y) = geometry.Place((cell.Column, 0, range.Row, 0));
            var drawing = AddPicture(file, (x + nth * PictureStep, y + nth * PictureStep, (long)Math.Round(size.Width * EmuPerPoint), (long)Math.Round(size.Height * EmuPerPoint)));
            if (picture.Description.Length > 0)
                drawing.Description = picture.Description;
            if (asReference)
                drawing.Edit(shape => Refer(shape, new CellRef(cell.Row, cell.Column)));
            else
                this[cell] = CellValue.Empty;
            laid.Add(drawing);
        }
        return laid;

        void Refer(XElement shape, CellRef cell)
        {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main", aif = DrawingLinks.PictureNamespace;
            shape.Descendants().First(e => e.Name.LocalName == "cNvPicPr").Add(new XElement(a + "extLst", new XElement(a + "ext", new XAttribute("uri", DrawingLinks.PictureUri),
                new XElement(aif + "imageFormula", new XAttribute(XNamespace.Xmlns + "aif", aif.NamespaceName), new XAttribute("formula", Culture.EnUS.SheetName(Name) + "!" + cell)))));
        }
    }

    /// <summary>Takes the pictures of cells given by their names ("B2:C5") out of the cells and lays them over them.</summary>
    public IReadOnlyList<SheetDrawing> PlacePicturesOverCells(string range, bool asReference = false) => PlacePicturesOverCells(RangeRef.Parse(range), asReference);
}
