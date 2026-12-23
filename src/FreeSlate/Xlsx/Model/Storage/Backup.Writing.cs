using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Model.Storage;

sealed partial class Backup
{
    /// <summary>
    /// The folder the paths of the log begin with. Excel writes the one its engine worked in, somewhere in the user's profile; it reads any.
    /// </summary>
    const string Root = @"\\?\C:\VertiPaq";

    /// <summary>
    /// Writes a part: the list of partitions, the files of all objects one after the other, the log that tells what they are, the directory.
    /// </summary>
    /// <param name="name">What the database is called.</param>
    public static byte[] Write(IReadOnlyList<BackupGroup> groups, string id, string name, int language, DateTime saved)
    {
        using var part = new MemoryStream();
        part.SetLength(Page);
        part.Position = Page;
        var time = saved.ToFileTimeUtc().ToString(CultureInfo.InvariantCulture);
        var directory = new StringBuilder("<VirtualDirectory>");
        var log = new StringBuilder(4096);
        var count = 0;

        AddText("PARTITIONS", Partitions(groups, id));
        log.Append("<BackupLog><BackupRestoreSyncVersion>11.53</BackupRestoreSyncVersion><ServerRoot>").Append(Root)
            .Append("</ServerRoot><SvrEncryptPwdFlag>true</SvrEncryptPwdFlag><ServerEnableBinaryXML>false</ServerEnableBinaryXML>")
            .Append("<ServerEnableCompression>false</ServerEnableCompression><CompressionFlag>true</CompressionFlag><EncryptionFlag>false</EncryptionFlag><ObjectName>")
            .Append(Escape(name)).Append("</ObjectName><ObjectId>").Append(Escape(id))
            .Append(CultureInfo.InvariantCulture, $"</ObjectId><Write>ReadWrite</Write><OlapInfo>false</OlapInfo><Collations/><Languages><Language>{language}</Language></Languages><FileGroups>");
        foreach (var group in groups)
        {
            log.Append(CultureInfo.InvariantCulture, $"<FileGroup><Class>{group.Kind}</Class><ID>{Escape(group.Id)}</ID><Name>{Escape(group.Name)}</Name><ObjectVersion>{group.Version}</ObjectVersion>")
                .Append(CultureInfo.InvariantCulture, $"<PersistLocation>{group.Place}</PersistLocation><PersistLocationPath>{Root}\\{Escape(group.Folder)}</PersistLocationPath><StorageLocationPath/>")
                .Append(CultureInfo.InvariantCulture, $"<ObjectID>{Escape(group.ObjectId)}</ObjectID><FileList>");
            foreach (var file in group.Files)
            {
                var key = Guid.NewGuid().ToString("N").ToUpperInvariant()[..20];
                log.Append(CultureInfo.InvariantCulture, $"<BackupFile><Path>{Root}\\{Escape(file.Name)}</Path><StoragePath>{key}</StoragePath><LastWriteTime>{time}</LastWriteTime><Size>{file.Size}</Size></BackupFile>");
                var start = part.Position;
                file.WriteTo(part);
                Enter(key, start);
            }
            log.Append("</FileList></FileGroup>");
        }
        AddText("LOG", log.Append("</FileGroups></BackupLog>"));

        // The directory begins on a page of its own and ends with one.
        part.Position = Pages(part.Position);
        var at = part.Position;
        var entries = Encoding.Unicode.GetBytes(directory.Append("</VirtualDirectory>").ToString());
        part.Write(entries);
        part.SetLength(Pages(part.Position));
        part.Position = 0;
        part.Write(Encoding.Unicode.GetBytes(string.Create(CultureInfo.InvariantCulture,
            $"\uFEFF{Signature}<BackupLog><BackupRestoreSyncVersion>150</BackupRestoreSyncVersion><Fault>false</Fault><faultcode>43981</faultcode><ErrorCode>true</ErrorCode>")
            + "<EncryptionFlag>false</EncryptionFlag><EncryptionKey>6</EncryptionKey><ApplyCompression>true</ApplyCompression>"
            + string.Create(CultureInfo.InvariantCulture, $"<m_cbOffsetHeader>{at}</m_cbOffsetHeader><DataSize>{entries.Length}</DataSize><Files>{count}</Files><ObjectID>{NewId()}</ObjectID><m_cbOffsetData>{Page}</m_cbOffsetData></BackupLog>")));
        return part.ToArray();

        // The first file and the last are texts, not packed.
        void AddText(string key, StringBuilder text)
        {
            var start = part.Position;
            var bytes = Encoding.Unicode.GetBytes("\uFEFF" + text);
            part.Write(bytes);
            Span<byte> behind = stackalloc byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(behind, Checksum.Of(bytes));
            part.Write(behind);
            Enter(key, start);
        }

        void Enter(string key, long start)
        {
            directory.Append(CultureInfo.InvariantCulture, $"<BackupFile><Path>{key}</Path><Size>{part.Position - start}</Size><m_cbOffsetHeader>{start}</m_cbOffsetHeader><Delete>false</Delete>")
                .Append(CultureInfo.InvariantCulture, $"<CreatedTimestamp>{time}</CreatedTimestamp><Access>{time}</Access><LastWriteTime>{time}</LastWriteTime></BackupFile>");
            count++;
        }
    }

    /// <summary>Names the partitions of all tables, which nobody reads.</summary>
    static StringBuilder Partitions(IReadOnlyList<BackupGroup> groups, string id)
    {
        var text = new StringBuilder("<Partitions>");
        foreach (var group in groups)
        {
            if (group.Kind != BackupGroup.Partition)
                continue;
            long size = 0;
            foreach (var file in group.Files)
                size += file.Size;
            text.Append(CultureInfo.InvariantCulture, $"<Partition><ObjectPath>LocalCube.{Escape(id)}.Model.{Escape(group.Id)}.{Escape(group.Id)}</ObjectPath><Name>{Escape(group.Name)}</Name><DataSize>{size}</DataSize>")
                .Append("<Location/><DataSourceID/><DataSourceName/><ConnectionString/></Partition>");
        }
        return text.Append("</Partitions>");
    }

    static string Escape(string text) => DefinitionText.Escape(text);

    static long Pages(long length) => (length + Page - 1) / Page * Page;

    /// <summary>A number for an object that has none yet, as the engine writes them.</summary>
    public static string NewId() => Guid.NewGuid().ToString("D").ToUpperInvariant();
}
