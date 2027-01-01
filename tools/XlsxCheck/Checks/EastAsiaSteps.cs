using System.Globalization;
using System.IO.Compression;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// What East Asia has of its own in dates: typed with the signs of their parts and by eras, and the formats behind the numbers 27 to
/// 36 and 50 to 58, which files from there name without a code. What a German Excel makes of both is measured; the rest is the
/// specification's (ECMA-376, 18.8.30).
/// </summary>
sealed class EastAsiaSteps : SmallSteps
{
    public override string Name => "eastasia";

    public override void Run(string folder)
    {
        Typed();
        Numbers(folder);
    }

    void Typed()
    {
        const string Date = "yyyy\"年\"m\"月\"d\"日\"", Korean = "yyyy\"년\"\\ mm\"월\"\\ dd\"일\"", Era = "[$-411]ggge\"年\"m\"月\"d\"日\"", Letter = "[$-411]ge\\.m\\.d";
        string[] japan =
        [
            "2026年1月2日|46024|" + Date + "|2026年1月2日", "2026年 1月 2日|46024|" + Date + "|2026年1月2日", "26年1月2日|46024|" + Date + "|2026年1月2日",
            "1月2日|46024|m\"月\"d\"日\"|1月2日", "2026年1月|46023|yyyy\"年\"m\"月\"|2026年1月",
            "令和8年1月2日|46024|" + Era + "|令和8年1月2日", "令和元年5月1日|43586|" + Era + "|令和1年5月1日", "平成30年5月1日|43221|" + Era + "|平成30年5月1日", "昭和50年1月2日|27396|" + Era + "|昭和50年1月2日",
            "R8.1.2|46024|" + Letter + "|R8.1.2", "h30/5/1|43221|" + Letter + "|H30.5.1", "S50-1-2|27396|" + Letter + "|S50.1.2",
            "10時30分|0.4375|h\"時\"mm\"分\"|10時30分", "10時30分15秒|0.43767361111111114|h\"時\"mm\"分\"ss\"秒\"|10時30分15秒", "午後10時30分|0.9375|h\"時\"mm\"分\"|22時30分",
            "2026年1月2日 10時30分|46024.4375|m/d/yyyy h:mm|2026/01/02 10:30", "2026年1月2日 10:30|46024.4375|m/d/yyyy h:mm|2026/01/02 10:30", "R8.1.2 10:30|46024.4375|m/d/yyyy h:mm|2026/01/02 10:30",
            "2026年13月2日", "2026年2月30日", "2026年", "1月", "令和8年", "令和8年1月", "令和年1月2日", "R8.1", "R0.1.2", "X8.1.2", "10時", "25時30分", "10時61分", "民國115年1月2日", "2026년 1월 2일", "2026年1月2日x",
        ];
        Of("ja-JP", japan);
        Of("zh-CN", "2026年1月2日|46024|" + Date + "|2026年1月2日", "1月2日|46024|m\"月\"d\"日\"|1月2日", "10时30分|0.4375|h\"时\"mm\"分\"|10时30分", "下午10时30分|0.9375|上午/下午h\"时\"mm\"分\"|下午10时30分",
            "上午12时30分15秒|0.021006944444444446|上午/下午h\"时\"mm\"分\"ss\"秒\"|上午12时30分15秒", "令和8年1月2日", "R8.1.2", "下午13时30分");
        Of("zh-TW", "2026年1月2日|46024|" + Date + "|2026年1月2日", "民國115年1月2日|46024|[$-404]e\"年\"m\"月\"d\"日\"|115年1月2日", "中華民國元年1月2日|4385|[$-404]e\"年\"m\"月\"d\"日\"|1年1月2日", "10時30分|0.4375|hh\"時\"mm\"分\"|10時30分");
        Of("ko-KR", "2026년 1월 2일|46024|" + Korean + "|2026년 01월 02일", "2026년1월2일|46024|" + Korean + "|2026년 01월 02일", "1월 2일|46024|mm\"월\"\\ dd\"일\"|01월 02일", "10시 30분|0.4375|h\"시\"\\ mm\"분\"|10시 30분", "2026年1月2日");
        // German Excel takes none of them (measured).
        Of("de-DE", [.. japan.Select(t => t.Split('|')[0])]);

        void Of(string region, params string[] typed)
        {
            using var book = Workbook.Create();
            book.Culture = Culture.Get(region);
            book.Clock = () => new DateTime(2026, 5, 1);
            var sheet = book.Sheets[0];
            foreach (var line in typed)
            {
                var parts = line.Split('|');
                sheet.ClearCells("A1");
                sheet.Enter("A1", parts[0]);
                var held = sheet["A1"];
                Is($"{region}: {parts[0]}", parts.Length == 1 ? "text General " + parts[0] : string.Join(' ', parts[1..]),
                    held.Kind == ValueKind.Number ? $"{held.Number.ToString("R", CultureInfo.InvariantCulture)} {sheet.Style("A1").NumberFormatCode} {sheet.Style("A1").NumberFormat(book.Culture).Format(held, book.Culture).Text}" : $"text {sheet.Style("A1").NumberFormatCode} {held.Text}");
                // What the format shows is the same again when it is typed, but for a year of Taiwan's without its era.
                if (parts.Length == 1 || parts[2].Contains("h:mm", StringComparison.Ordinal) || parts[2].StartsWith("[$-404]e", StringComparison.Ordinal))
                    continue;
                sheet.ClearCells("C1");
                sheet.SetValue(0, 1, held);
                sheet.Format("B1", new FormatChange { NumberFormat = parts[2] });
                sheet.Enter("C1", parts[3]);
                Is($"{region}: {parts[0]}: typed as it is shown", held.Number, sheet["C1"].Number);
            }
        }
    }

    void Numbers(string folder)
    {
        string[] usual = ["General", "0", "0.00", "#,##0", "#,##0.00"];
        foreach (var region in new[] { "de-DE", "fr-FR", "en-US" })
        {
            for (var id = 23; id <= 90; id++)
            {
                var wanted = id switch
                {
                    (>= 27 and <= 31) or 36 or (>= 50 and <= 58) or 71 or 72 => "m/d/yyyy", >= 32 and <= 35 or 77 => "h:mm:ss", >= 59 and <= 62 => usual[id - 58], 67 => "0%", 68 => "0.00%", 69 => "# ?/?", 70 => "# ??/??",
                    73 => "d-mmm-yy", 74 => "d-mmm", 75 => "mmm-yy", 76 => "h:mm", 78 => "m/d/yyyy h:mm", 79 => "mm:ss", 80 => "[h]:mm:ss", 81 => "mm:ss.0", < 27 or > 81 => "General", _ => null,
                };
                if (wanted != null)
                    Is($"{region}: number {id}", wanted, Shown(region, id).Code);
            }
        }
        Is("de-DE: 31 shows a date", "02.01.2026", Shown("de-DE", 31).Text);
        Is("de-DE: 33 shows a time", "12:30:00", Shown("de-DE", 33).Text);
        foreach (var (region, shown) in new[]
        {
            ("ja-JP", "R8.1.2|令和8年1月2日|令和8年1月2日|1/2/26|2026年1月2日|12時30分|12時30分00秒|2026年1月|1月2日|R8.1.2|R8.1.2|令和8年1月2日|2026年1月|1月2日|令和8年1月2日|2026年1月|1月2日|R8.1.2|令和8年1月2日"),
            ("zh-CN", "2026年1月|1月2日|1月2日|1-2-26|2026年1月2日|12时30分|12时30分00秒|下午12时30分|下午12时30分00秒|2026年1月|2026年1月|1月2日|2026年1月|1月2日|1月2日|下午12时30分|下午12时30分00秒|2026年1月|1月2日"),
            ("zh-TW", "115/1/2|115年1月2日|115年1月2日|1/2/26|2026年1月2日|12時30分|12時30分00秒|下午12時30分|下午12時30分00秒|115/1/2|115/1/2|115年1月2日|下午12時30分|下午12時30分00秒|115年1月2日|下午12時30分|下午12時30分00秒|115/1/2|115年1月2日"),
            ("ko-KR", "2026年 01月 02日|01-02|01-02|01-02-26|2026년 01월 02일|12시 30분|12시 30분 00초|2026-01-02|2026-01-02|2026年 01月 02日|2026年 01月 02日|01-02|2026-01-02|2026-01-02|01-02|2026-01-02|2026-01-02|2026年 01月 02日|01-02"),
        })
        {
            var texts = shown.Split('|');
            for (var i = 0; i < texts.Length; i++)
                Is($"{region}: number {(i < 10 ? 27 + i : 40 + i)}", texts[i], Shown(region, i < 10 ? 27 + i : 40 + i).Text);
        }
        // Files of the other formats show the same.
        foreach (var region in new[] { "de-DE", "ja-JP" })
        {
            foreach (var id in new[] { 27, 31, 33, 57, 68, 81 })
            {
                foreach (var ending in new[] { ".xls", ".xlsb", ".ods" })
                {
                    var file = Path.Combine(folder, $"{region}{id}{ending}");
                    var shown = Shown(region, id, file).Text;
                    using var again = Workbook.Open(file);
                    again.Culture = Culture.Get(region);
                    Is($"{region}: number {id} in {ending}", shown, again.Sheets[0].Text(0, 0));
                }
            }
        }

        static (string Code, string Text) Shown(string region, int id, string? kept = null)
        {
            byte[] file;
            using (var book = Workbook.Create())
            {
                book.Sheets[0].SetValue(0, 0, 46024.520833333333);
                book.Sheets[0].Format("A1", new FormatChange { NumberFormat = "0.0000" });
                file = book.ToArray();
            }
            using var buffer = new MemoryStream();
            buffer.Write(file);
            using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
            {
                string styles;
                using (var reader = new StreamReader(zip.GetEntry("xl/styles.xml")!.Open()))
                    styles = reader.ReadToEnd();
                zip.GetEntry("xl/styles.xml")!.Delete();
                var (from, to) = (styles.IndexOf("<numFmts", StringComparison.Ordinal), styles.IndexOf("</numFmts>", StringComparison.Ordinal) + 10);
                using var writer = new StreamWriter(zip.CreateEntry("xl/styles.xml").Open());
                writer.Write(styles.Remove(from, to - from).Replace("numFmtId=\"164\"", $"numFmtId=\"{id}\"", StringComparison.Ordinal));
            }
            using var again = Workbook.Open(buffer.ToArray());
            again.Culture = Culture.Get(region);
            again.Sheets[0].SetColumnWidth("A", 40);
            if (kept != null)
                again.Save(kept);
            return (again.Sheets[0].Style("A1").NumberFormatCode, again.Sheets[0].Text(0, 0));
        }
    }
}
