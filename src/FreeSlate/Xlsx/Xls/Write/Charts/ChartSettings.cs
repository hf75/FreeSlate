namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// Settings of a chart that came with Excel 2007 and have no record of their own ([MS-XLS] 2.5.340 XmlTkChain): each a
/// kind of value, a name by number, and the value.
/// </summary>
sealed class ChartSettings
{
    readonly BiffWriter chain = new();

    /// <param name="parent">The number of the element the settings belong to.</param>
    public ChartSettings(int parent) => chain.U8(0).U8(0).U16(parent);

    BiffWriter Name(int kind, int name) => chain.U8(kind).U8(0).U16(name);

    public ChartSettings Start(int name)
    {
        Name(0, name);
        return this;
    }

    public ChartSettings End(int name)
    {
        Name(1, name);
        return this;
    }

    public ChartSettings Mark(int name, bool value)
    {
        Name(2, name).U16(value ? 1 : 0);
        return this;
    }

    public ChartSettings Number(int name, double value)
    {
        Name(3, name).I32(0).F64(value);
        return this;
    }

    public ChartSettings Whole(int name, int value)
    {
        Name(4, name).I32(value);
        return this;
    }

    public ChartSettings Text(int name, string value)
    {
        Name(5, name).I32(value.Length).Characters(value, true);
        return this;
    }

    public ChartSettings Choice(int name, int value)
    {
        Name(6, name).U16(value);
        return this;
    }

    /// <param name="value">A package with markup (<see cref="ChartPackage"/>).</param>
    public ChartSettings Package(int name, byte[] value)
    {
        Name(7, name).I32(value.Length).Bytes(value);
        return this;
    }

    /// <summary>Ends a record with the chain.</summary>
    public void Write(BiffWriter record) => record.I32(chain.Length).Bytes(chain.Written).I32(0).End();
}
