using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>CustomViews: what the workbook looked like when a macro or the user kept it (<see cref="Workbook.CustomViews"/>).</summary>
sealed class CustomViewsObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<CustomViewsObject>("CustomViews", t =>
    {
        t.Collection("CustomView", o => o.Book.CustomViews.Count, (o, index) => o.Find(index), index: "ViewName");
        // A view that has the name goes for the new one, without a question (measured).
        t.Method("Add(ViewName As String, [PrintSettings], [RowColSettings]) As CustomView", (o, a) =>
            a[0].ToText().Trim() is { Length: > 0 and <= 255 } name ? new CustomViewObject(o.Book, o.Book.CustomViews.Add(name, a.Flag(1, true), a.Flag(2, true))) : throw ExcelErrors.Invalid());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    /// <summary>The view of a place or a name; error 5 where there is none (measured: not 9).</summary>
    CustomViewObject Find(VbaValue index)
    {
        var views = Book.CustomViews;
        return ArgumentReading.Place(index, views.Count, i => views[i].Name) is >= 0 and var place ? new CustomViewObject(Book, views[place]) : throw ExcelErrors.Invalid();
    }
}

/// <summary>One of them. Showing it raises no events, though it may select other cells and bring another sheet to the front (measured).</summary>
sealed class CustomViewObject(Workbook book, CustomView view) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<CustomViewObject>("CustomView", t =>
    {
        t.Get("Name As String", o => o.View.Name);
        t.Get("PrintSettings As Boolean", o => o.View.PrintSettings);
        t.Get("RowColSettings As Boolean", o => o.View.RowColumnSettings);
        t.Method("Show", o => o.View.Show());
        t.Method("Delete", o => o.View.Delete());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    CustomView View
    {
        get
        {
            _ = Book;
            try
            {
                _ = view.Name;
                return view;
            }
            catch (InvalidOperationException)
            {
                throw ExcelErrors.Deleted();
            }
        }
    }
}
