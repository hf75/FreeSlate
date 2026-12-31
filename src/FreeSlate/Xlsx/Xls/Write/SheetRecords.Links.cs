using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Hyperlinks.
    sealed partial class SheetRecords
    {
        static readonly Guid LinkClass = new("79EAC9D0-BAF9-11CE-8C82-00AA004BA90B");
        static readonly Guid UrlClass = new("79EAC9E0-BAF9-11CE-8C82-00AA004BA90B");
        static readonly Guid FileClass = new("00000303-0000-0000-C000-000000000046");

        /// <summary>What stands behind every address Excel writes: the number of the data and how the address is to be read ([MS-OSHARED] 2.3.7.6).</summary>
        static readonly Guid UrlData = new("F4815879-1D3B-487F-AF2C-825DC4852763");

        void HyperlinkRecords()
        {
            foreach (var section in SectionsOf("hyperlinks"))
            {
                foreach (var link in Children(section, "hyperlink"))
                    HyperlinkRecord(link);
            }
        }

        /// <summary>A link of a range of cells ([MS-OSHARED] 2.3.7.1): where it goes, a place there, the text it stands for, and the text shown when the mouse rests on it.</summary>
        void HyperlinkRecord(XElement link)
        {
            if (!RangeRef.TryParse(Text(link, "ref") ?? "", out var whole) || Within(whole) is not { } range)
                return;
            string? target = null;
            if (RelationshipId(link) is { } id && sheet.Part != null)
                target = sheet.Workbook.Package.Relationship(sheet.Part, id) is { External: true } relationship ? relationship.Target : null;
            var place = Text(link, "location") is { Length: > 0 } location ? XString.Decode(location) : null;
            if (target == null && place == null)
                return;
            // The text the link stands for: where the .xlsx says none, that of its first cell, as Excel writes it.
            var display = Text(link, "display") is { } shown ? XString.Decode(shown) : sheet.Text(range.Row, range.Column);
            // An address as a whole begins with its kind; every other target is a file beside the workbook.
            var address = target != null && Scheme(target);
            var file = target == null || address && !target.StartsWith("file:", StringComparison.OrdinalIgnoreCase) || target.Contains("/../", StringComparison.Ordinal) ? null : FilePath(target);
            var url = target != null && file == null ? Cut(target, Openable.LongestPlace) : "";
            // Excel opens no file in which the end of a record parts an address (measured), so the text gives way to it, and the place where that is not enough.
            var room = BiffWriter.Largest - 32 - (file?.Length ?? (target != null ? 46 + 2 * url.Length : 0));
            if (place != null)
            {
                place = Cut(place, Math.Min(Openable.LongestPlace, (room - 6) / 2));
                room -= 6 + 2 * place.Length;
            }
            display = Cut(display, Math.Max((room - 6) / 2, 0));
            Output.Begin(Rt.HLink);
            Ref8(range);
            Span<byte> number = stackalloc byte[16];
            LinkClass.TryWriteBytes(number);
            Output.Bytes(number).U32(2);
            Output.U32((target != null ? 1u : 0) | (address ? 2u : 0) | (place != null ? 8u : 0) | (display.Length > 0 ? 0x14u : 0));
            if (display.Length > 0)
                LinkText(display);
            if (file != null)
                Output.Bytes(file);
            else if (target != null)
            {
                UrlClass.TryWriteBytes(number);
                Output.Bytes(number).I32(2 * (url.Length + 1) + 24).Characters(url, true).U16(0);
                UrlData.TryWriteBytes(number);
                Output.Bytes(number).U32(0).U32(0x0300ABA5);
            }
            if (place != null)
                LinkText(place);
            Output.End();
            if (Text(link, "tooltip") is { Length: > 0 } tip)
            {
                Output.Begin(Rt.HLinkTooltip).U16(Rt.HLinkTooltip);
                Ref8(range);
                Output.Characters(Cut(XString.Decode(tip), 255), true).U16(0).End();
            }
        }

        /// <summary>Whether an address names its kind (http:, mailto:, file:); the letter of a drive is none.</summary>
        static bool Scheme(string target)
        {
            var colon = target.IndexOf(':');
            return colon > 1 && target.AsSpan(0, colon).IndexOfAnyExcept("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+-.") < 0;
        }

        /// <summary>A text with its length, the closing zero counted.</summary>
        void LinkText(string text) => Output.I32(text.Length + 1).Characters(text, true).U16(0);

        /// <summary>
        /// The path of a file ([MS-OSHARED] 2.3.7.8): how many folders up it begins, then the rest in bytes and, where those cannot say it, in Unicode. Without the second
        /// Excel opens no file in which the first has more than 260 (measured).
        /// </summary>
        static byte[] FilePath(string target)
        {
            var path = target.StartsWith("file:///", StringComparison.OrdinalIgnoreCase) ? target[8..] : target.StartsWith("file:", StringComparison.OrdinalIgnoreCase) ? target[5..] : target;
            if (path.Contains('%'))
                path = Uri.UnescapeDataString(path);
            path = Cut(path.Replace('/', '\\'), 2083);
            var up = 0;
            while (path.StartsWith(@"..\", StringComparison.Ordinal))
                (up, path) = (up + 1, path[3..]);
            var plain = new byte[path.Length + 1];
            var narrow = path.Length <= 260;
            for (var i = 0; i < path.Length; i++)
            {
                narrow &= path[i] < 0x80;
                plain[i] = path[i] < 0x100 ? (byte)path[i] : (byte)'?';
            }
            var made = new MemoryStream();
            using var output = new BinaryWriter(made);
            output.Write(FileClass.ToByteArray());
            output.Write((ushort)up);
            output.Write(plain.Length);
            output.Write(plain);
            // How long the name of a server at the beginning is, all bits for none; then a fixed number and twenty bytes that say nothing.
            var server = path.StartsWith(@"\\", StringComparison.Ordinal) && path.IndexOf('\\', 2) is > 2 and var end ? end : 0xFFFF;
            output.Write((ushort)server);
            output.Write((ushort)0xDEAD);
            output.Write(new byte[20]);
            output.Write(narrow ? 0 : 4 + 2 + 2 * path.Length);
            if (!narrow)
            {
                output.Write(2 * path.Length);
                output.Write((ushort)3);
                output.Write(Encoding.Unicode.GetBytes(path));
            }
            return made.ToArray();
        }
    }
}
