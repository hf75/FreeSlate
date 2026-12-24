using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Checks;

/// <summary>Gives formulas the files that lie beside the questions, and no others.</summary>
sealed class FilesBeside(string folder) : IConnectionSource
{
    public ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel) => new((SourceTable?)null);

    public ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel)
    {
        var (root, name) = (Path.GetFullPath(folder), request.ConnectionString.Replace("file:///", "", StringComparison.Ordinal));
        if (!name.StartsWith(Questions.Files, StringComparison.Ordinal))
            return new((byte[]?)null);
        var file = Path.GetFullPath(root + name[Questions.Files.Length..].Replace('\\', Path.DirectorySeparatorChar));
        return new(file.StartsWith(root, StringComparison.Ordinal) && File.Exists(file) ? File.ReadAllBytes(file) : null);
    }
}
