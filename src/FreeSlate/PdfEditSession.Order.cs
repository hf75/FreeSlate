namespace FreeSlate;

public sealed partial class PdfEditSession
{
    /// <summary>Let texts, pictures and drawings lie above everything else that their pages draw. Among themselves they keep their order.
    /// Comments, fields and links still lie above them, and who reads the document by its tags does not notice a difference.</summary>
    /// <param name="items">Some of <see cref="PdfDocument.PageItems"/>.</param>
    public void BringToFront(params IReadOnlyList<PdfPageItem> items) => Order(Named("Bring",items)+" to front",items,ItemMove.Front);

    /// <summary>Let texts, pictures and drawings lie below everything else that their pages draw. Among themselves they keep their order.</summary>
    /// <param name="items">Some of <see cref="PdfDocument.PageItems"/>.</param>
    public void SendToBack(params IReadOnlyList<PdfPageItem> items) => Order(Named("Send",items)+" to back",items,ItemMove.Back);

    /// <summary>Let texts, pictures and drawings go one step up: above the next thing that lies over one of them. What does not share any
    /// place of the page with them does not count as a step, because nobody would see it. Nothing happens if nothing lies over them.</summary>
    /// <param name="items">Some of <see cref="PdfDocument.PageItems"/>.</param>
    public void BringForward(params IReadOnlyList<PdfPageItem> items) => Order(Named("Bring",items)+" forward",items,ItemMove.Forward);

    /// <summary>Let texts, pictures and drawings go one step down: below the next thing that lies under one of them. Nothing happens if
    /// there is nothing.</summary>
    /// <param name="items">Some of <see cref="PdfDocument.PageItems"/>.</param>
    public void SendBackward(params IReadOnlyList<PdfPageItem> items) => Order(Named("Send",items)+" backward",items,ItemMove.Backward);

    void Order(string name,IReadOnlyList<PdfPageItem> items,ItemMove move)
    {
        if (Given(items) is not { Length:>0 } some) return;
        Step(name,(pdf,plan) => pdf.BuildItemOrder(plan,some,move,CancellationToken));
    }
}
