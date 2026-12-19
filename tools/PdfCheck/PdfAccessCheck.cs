using FreeSlate;

internal static class PdfAccessCheck
{
    // Exercise public operations, without returning extracted data or writing files.
    public static object Run(PdfDocument doc)
    {
        var operations = new Dictionary<string, bool>();
        void Test(string name, Action operation)
        {
            try { operation(); operations.Add(name, true); }
            catch (UnauthorizedAccessException) { operations.Add(name, false); }
        }
        Test("page", () => doc.ReadPage(1));
        Test("printScene", () => doc.ReadPageForUsage(1, "Print"));
        Test("usage", () => doc.ReadPageForUsage(1, "Export"));
        Test("scene", () => doc.Scene(1));
        Test("text", () => doc.Text(1));
        Test("logical", () => doc.LogicalText(1));
        Test("assistive", () => doc.AccessibilityText(1));
        Test("html", () => PdfConverter.ToHtml(doc));
        Test("scenes", () => PdfConverter.ToScenes(doc));
        Test("structure", () => _ = doc.Structure);
        Test("structureParent", () => doc.StructureParent(0));
        Test("structureId", () => doc.StructureElementById("root"u8));
        Test("fields", () => _ = doc.Fields);
        Test("xfaValues", () => _ = doc.XfaValues);
        Test("xfdf", () => doc.WriteXfdf(Stream.Null));
        Test("metadata", () => _ = doc.Metadata);
        Test("thumbnail", () => doc.PageThumbnail(1));
        if (doc.XfaPackets.Count > 0) Test("xfaPacket", () => doc.ReadXfaPacket(0));
        foreach (var item in doc.Attachments)
        {
            Test("attachment" + item.Index, () => doc.ReadAttachment(item.Index));
            Test("fork" + item.Index, () => doc.ReadAttachmentResourceFork(item.Index));
            if (item.HasThumbnail) Test("attachmentThumbnail" + item.Index, () => doc.AttachmentThumbnail(item.Index));
        }
        for (int i = 0; i < doc.Media.Count; i++)
        {
            if (doc.Media[i].Assets.Count == 0) continue;
            Test("media" + i, () => doc.ReadMediaAsset(i));
            if (doc.Media[i].Type is "Sound" or "SoundAction")
                Test("wave" + i, () => doc.ReadSoundWave(i));
        }
        var hits = doc.FindText("needle").Take(4).ToList();
        return new { doc.Title, doc.AccessRights, Operations = operations, Hits = hits.Count,
            Previews = hits.Count(hit => hit.Preview != "") };
    }
}
