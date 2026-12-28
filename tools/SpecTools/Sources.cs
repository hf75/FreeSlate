namespace SpecTools;

/// <summary>Where the specification sources come from and where they live locally.</summary>
public static class Sources
{
    public sealed record Download(string Url, string FileName);

    const string Ecma = "https://ecma-international.org/wp-content/uploads/";
    const string MsOpenSpecs = "https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/";
    const string MsWindowsSpecs = "https://winprotocoldocs-bhdugrdyduf5h2e4.b02.azurefd.net/";
    const string Oasis = "https://docs.oasis-open.org/office/OpenDocument/v1.3/os/";
    const string MsSqlSpecs = "https://sqlprotocoldocs-cgcjdngdb5dee9c6.b02.azurefd.net/";

    public static readonly Download[] Downloads =
    [
        new(Ecma + "ECMA-376-1_5th_edition_december_2016.zip", "ECMA-376-1_5th_edition_december_2016.zip"),
        new(Ecma + "ECMA-376-2_5th_edition_december_2021.zip", "ECMA-376-2_5th_edition_december_2021.zip"),
        new(Ecma + "ECMA-376-3_5th_edition_december_2015.zip", "ECMA-376-3_5th_edition_december_2015.zip"),
        new(Ecma + "ECMA-376-4_5th_edition_december_2016.zip", "ECMA-376-4_5th_edition_december_2016.zip"),
        new(MsOpenSpecs + "MS-OI29500/%5bMS-OI29500%5d.pdf", "MS-OI29500.pdf"),
        new(MsOpenSpecs + "MS-DOCX/%5bMS-DOCX%5d.pdf", "MS-DOCX.pdf"),
        new(MsOpenSpecs + "MS-PPTX/%5bMS-PPTX%5d.pdf", "MS-PPTX.pdf"),
        new(MsOpenSpecs + "MS-ODRAWXML/%5bMS-ODRAWXML%5d.pdf", "MS-ODRAWXML.pdf"),
        new(MsOpenSpecs + "MS-XLSX/%5bMS-XLSX%5d.pdf", "MS-XLSX.pdf"),
        new("https://raw.githubusercontent.com/dotnet/Open-XML-SDK/main/data/namespaces.json", "openxml-sdk-namespaces.json"),
        new(Oasis + "part3-schema/OpenDocument-v1.3-os-part3-schema.html", "odf/part3.html"),
        new(Oasis + "schemas/OpenDocument-v1.3-schema.rng", "odf/schemas/OpenDocument-v1.3-schema.rng"),
        new(Oasis + "schemas/OpenDocument-v1.3-manifest-schema.rng", "odf/schemas/OpenDocument-v1.3-manifest-schema.rng"),
        // Older and binary files: workbooks, drawings, compound files with their properties, encryption.
        Microsoft("MS-XLS", folder: "ms-xls/"), Microsoft("MS-XLSB", folder: "ms-xlsb/"), Microsoft("MS-CTXLS"), Microsoft("MS-ODRAW"), Microsoft("MS-OSHARED"), Microsoft("MS-OFFCRYPTO"),
        Microsoft("MS-CFB", MsWindowsSpecs), Microsoft("MS-OLEPS", MsWindowsSpecs), Microsoft("MS-OLEDS", MsWindowsSpecs), Microsoft("MS-XCA", MsWindowsSpecs),
        // Macros and dialogs, queries, the data model.
        Microsoft("MS-OVBA"), Microsoft("MS-VBAL"), Microsoft("MS-OFORMS"), Microsoft("MS-CUSTOMUI"), Microsoft("MS-QDEFF"), Microsoft("MS-XLDM"), Microsoft("MS-SSAS", MsSqlSpecs), Microsoft("MS-SSAS-T", MsSqlSpecs),
    ];

    static Download Microsoft(string name, string from = MsOpenSpecs, string folder = "") => new($"{from}{name}/%5b{name}%5d.pdf", $"{folder}{name}.pdf");

    /// <summary>Microsoft documents whose appendix contains full XML schemas of the Office extensions.</summary>
    public static readonly string[] MsSchemaDocs = ["MS-DOCX", "MS-PPTX", "MS-ODRAWXML", "MS-XLSX"];

    public static string EcmaPart1Pdf => Path.Combine(Repo.Ecma, "part1", "Ecma Office Open XML Part 1 - Fundamentals And Markup Language Reference.pdf");
    public static string EcmaPart4Pdf => Path.Combine(Repo.Ecma, "part4", "Ecma Office Open XML Part 4 - Transitional Migration Features.pdf");
    public static string TransitionalXsdDir => Path.Combine(Repo.Ecma, "part4", "xsd-transitional");
    public static string OpcXsdDir => Path.Combine(Repo.Ecma, "part2", "xsd");
    public static string GeometriesDir => Path.Combine(Repo.Ecma, "part1", "geometries");
    public static string ArtBordersDir => Path.Combine(Repo.Ecma, "part1", "art-borders");
    public static string OpenDocumentSchema => Path.Combine(Repo.Downloads, "odf", "schemas", "OpenDocument-v1.3-schema.rng");
    public static string OpenDocumentText => Path.Combine(Repo.Downloads, "odf", "part3.html");
    public static string SdkNamespacesJson => Path.Combine(Repo.Downloads, "openxml-sdk-namespaces.json");
    public static string MsPdf(string doc) => Path.Combine(Repo.Downloads, doc + ".pdf");
}
