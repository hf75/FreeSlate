using System.Globalization;
using System.Numerics;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>One non-increasing developer release level in a supplied chronology.
    /// Both ordinals are one based. Required distinguishes ISO 32000-1 from EC3 advice.</summary>
    public sealed record PdfReleaseOrderIssue(int Previous,int Current,bool Required);

    public static partial class PdfDeveloperRegistry
    {
        /// <summary>Check an externally supplied publication chronology. The order of
        /// entries in a PDF array and the order of document saves do not establish this.</summary>
        public static IReadOnlyList<PdfReleaseOrderIssue> CheckReleaseOrder(
            IReadOnlyList<PdfDeveloperExtension> publications,string edition)
        {
            ArgumentNullException.ThrowIfNull(publications);
            if (edition is not ("1.7" or "2.0")) throw new ArgumentOutOfRangeException(nameof(edition));
            if (publications.Count>65536) throw new ArgumentException("Extension publication limit.");
            var last=new Dictionary<(string Prefix,string Basis),(int Ordinal,BigInteger Number)>();
            var result=new List<PdfReleaseOrderIssue>();
            for (int i=0;i<publications.Count;i++)
            {
                var item=publications[i];
                if (item==null || !ValidPrefix(item.Prefix) || !PdfFile.IsVersion(item.BaseVersion) ||
                    string.CompareOrdinal(item.BaseVersion,edition)>0)
                    throw new ArgumentException("Invalid extension publication.",nameof(publications));
                var number=LevelNumber(item);
                var key=(item.Prefix,item.BaseVersion);
                if (last.TryGetValue(key,out var previous) && number<=previous.Number)
                    result.Add(new(previous.Ordinal,i+1,edition=="1.7"));
                last[key]=(i+1,number);
            }
            return result.AsReadOnly();
        }

        internal static bool ValidPrefix(string prefix) =>
            prefix is { Length:4 } and not "Type" && prefix.All(c=>c is > '\0' and <= '\u00ff');

        internal static BigInteger LevelNumber(PdfDeveloperExtension item)
        {
            if (item.ExtensionLevel is int n && item.WideExtensionLevel==null) return n;
            if (item.ExtensionLevel==null && item.WideExtensionLevel is { Length:>0 and <=310 } raw &&
                raw.AsSpan(raw[0]=='-' ? 1 : 0).IndexOfAnyExceptInRange('0','9')<0 &&
                BigInteger.TryParse(raw,NumberStyles.AllowLeadingSign,CultureInfo.InvariantCulture,out var number) &&
                (number<int.MinValue || number>int.MaxValue) && double.IsFinite((double)number) &&
                number.ToString(CultureInfo.InvariantCulture)==raw)
                return number;
            throw new ArgumentException("Expected one integer extension level.");
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal string? WideLevel(object? raw) =>
            IsInteger(raw) && raw is double n && (n<int.MinValue || n>int.MaxValue)
                ? ExactValue(raw).ToString(CultureInfo.InvariantCulture) : null;

        internal object WrittenLevel(PdfDeveloperExtension item)
        {
            var exact=PdfDeveloperRegistry.LevelNumber(item);
            if (item.ExtensionLevel is int n) return n;
            object value=(double)exact;
            numbers.Add(value,new(exact));
            return value;
        }
    }
}
