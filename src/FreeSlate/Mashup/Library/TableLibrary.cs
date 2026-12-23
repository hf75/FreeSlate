namespace FreeSlate.Mashup;

/// <summary>The functions of tables.</summary>
static class TableLibrary
{
    public static void Add(LibraryBuilder to)
    {
        TableMaking.Add(to);
        TableColumns.Add(to);
        TableRows.Add(to);
        TableOrder.Add(to);
        TableJoins.Add(to);
        TableGroups.Add(to);
        TableFuzzy.Add(to);
        TableShapes.Add(to);
        TableTypes.Add(to);
        TableProfile.Add(to);
        TableViews.Add(to);
    }
}
