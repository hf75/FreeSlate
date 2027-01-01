using System.Globalization;
using FreeSlate;
using FreeSlate.Docx.Layout;
using FreeSlate.Pptx;

namespace XlsxCheck.Checks;

/// <summary>
/// The date and time fields of slides in 79 languages: what PowerPoint 365 showed on 1 January 2027 at 1:26:03 under German regional
/// settings (read from the file it saved), and the names of the months Word's fields have.
/// </summary>
public sealed class SlideDateSteps : SmallSteps
{
    public override string Name => "slidedates";

    static readonly DateTime When = new(2027, 1, 1, 1, 26, 3);

    public override void Run(string folder)
    {
        var system = CultureInfo.GetCultureInfo("de-DE");
        foreach (var line in Shown.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var texts = line.TrimEnd('\r').Split('|');
            for (var kind = 0; kind < 14; kind++)
                Is($"datetime{kind} in {texts[0]}", texts[kind + 1], SlideDates.Text(kind == 0 ? "datetime" : "datetime" + kind, texts[0], When, system) ?? "x");
        }
        // The field of a date picker ("FigureOut") is the first of the list; a language nobody knows is English.
        Is("a date by itself", "1/1/2027", SlideDates.Text("datetimeFigureOut", "en-US", When, system));
        Is("no language", "1/1/2027", SlideDates.Text("datetime1", null, When, system));
        Is("another language", "Friday, January 1, 2027", SlideDates.Text("datetime2", "qq-QQ", When, system));
        Is("a day in French", "samedi 2 janvier 2027", SlideDates.Text("datetime2", "fr-FR", When.AddDays(1), system));
        Is("an afternoon", "3:05:09 PM", SlideDates.Text("datetime13", "en-US", new DateTime(2026, 11, 5, 15, 5, 9), system));
        // What else stands behind "datetime" is a picture of a date; "x" where PowerPoint leaves the saved text (1 January 2027, 9:50:20).
        foreach (var (picture, shown) in new[]
        {
            ("d", "1"), ("dd", "01"), ("ddd", "Fri"), ("dddd", "Friday"), ("ddddd", "Friday1"), ("M", "1"), ("MM", "01"), ("MMM", "Jan"), ("MMMMM", "January1"), ("mmm", "5050"),
            ("y", "27"), ("yyy", "x"), ("yyyy", "2027"), ("yyyyy", "202727"), ("h", "9"), ("hh:mm:ss", "09:50:20"), ("sss", "2020"), ("h AM/PM", "9 AM"), ("h:mm am/pm", "9:50 AM"),
            ("a/p", "AM"), ("tt", "tt"), ("d. MMMM yyyy", "1. January 2027"), ("dddd, MMMM dd, yyyy", "Friday, January 01, 2027"), ("'Week of' d MMM", "Week of 1 Jan"),
            ("d' of 'MMMM", "1 of January"), ("\"x\"d", "\"x\"1"), ("\\d d", "\\1 1"), ("DDDD", "Friday"), ("YY", "27"), ("SS", "20"), ("[h]:mm", "[9]:50"), ("[$-407]dddd", "[$-407]Friday"),
            ("''", "x"), ("'", "x"), ("d''d", "11"), ("d'd", "x"), ("'a''b'", "ab"), ("yyyy'年'M'月'd'日'", "2027年1月1日"), ("yyyy年M月d日", "2027年1月1日"), ("EEEE", "x"), ("b", "x"),
            ("0", "0"), ("01", "01"), ("14", "14"), ("+1", "+1"), ("1.5", "1.5"), ("1a", "1a"), ("'17'", "17"), ("'''1''7'", "17"), ("'Jan'yy", "Jan27"),
        })
            Is($"datetime{picture}", shown, SlideDates.Text("datetime" + picture, "en-US", new DateTime(2027, 1, 1, 9, 50, 20), system) ?? "x");
        // In languages of East Asia PowerPoint is not set up for, a picture has the names of the system's.
        foreach (var (language, picture, shown) in new[]
        {
            ("de-DE", "dddd, d MMMM yyyy", "Freitag, 1 Januar 2027"), ("fr-FR", "dddd, d MMMM yyyy", "vendredi, 1er janvier 2027"), ("fr-FR", "'x'd. MMMM", "x1. janvier"),
            ("es-ES", "ddd d MMM yy", "vi. 1 ene. 27"), ("ru-RU", "d MMMM", "1 января"), ("ru-RU", "MMMM", "январь"), ("pl-PL", "ddd d MMM yy", "pt. 1 sty 27"), ("pl-PL", "MMMM", "styczeń"),
            ("pl-PL", "h:mm am/pm", "9:50 AM"), ("tr-TR", "h:mm am/pm", "9:50 ÖÖ"), ("ja-JP", "dddd, d MMMM yyyy", "Freitag, 1 Januar 2027"), ("zh-CN", "ddd d MMM yy", "Fr 1 Jan 27"),
        })
            Is($"datetime{picture} in {language}", shown, SlideDates.Text("datetime" + picture, language, new DateTime(2027, 1, 1, 9, 50, 20), system) ?? "x");
        foreach (var line in Months.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var texts = line.TrimEnd('\r').Split('|');
            for (var month = 1; month <= 12; month++)
                Is($"month {month} as {texts[1]} in {texts[0]}", texts[month + 1], FieldEvaluator.Dated(new DateTime(2027, month, 1), texts[1], FieldEvaluator.LanguageCulture(texts[0])!));
        }
    }

    const string Shown = """
        en-US|1/1/2027|1/1/2027|Friday, January 1, 2027|1 January 2027|January 1, 2027|1-Jan-27|January 27|Jan-27|1/1/2027 1:26 AM|1/1/2027 1:26:03 AM|01:26|01:26:03|1:26 AM|1:26:03 AM
        en-GB|01/01/2027|01/01/2027|Friday, 01 January 2027|1 January, 2027|01 January 2027|1-Jan-27|January 27|Jan-27|01/01/2027 01:26|01/01/2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        en-AU|1/01/2027|1/01/2027|Friday, 1 January 2027|1 January, 2027|1 January 2027|1-Jan-27|January 27|Jan-27|1/01/2027 1:26 AM|1/01/2027 1:26:03 AM|01:26|01:26:03|1:26 AM|1:26:03 AM
        en-CA|2027-01-01|2027-01-01|Friday, January 1, 2027|1 January 2027|January 1, 2027|27-Jan-1|January 27|Jan-27|2027-01-01 1:26 AM|2027-01-01 1:26:03 AM|01:26|01:26:03|1:26 AM|1:26:03 AM
        en-IE|01/01/2027|01/01/2027|Friday 1 January 2027|1 January 2027|1 January 2027|1-Jan-27|January 27|Jan-27|01/01/2027 01:26|01/01/2027 01:26:03|01:26|01:26:03|1:26 am|1:26:03 am
        en-IN|01-01-2027|01-01-2027|Friday, 01 January 2027|1 January 2027|01 January 2027|1-Jan-27|January 27|Jan-27|01-01-2027 01:26|01-01-2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        en-NZ|1/01/2027|1/01/2027|Friday, 1 January 2027|1 January 2027|1 January 2027|1-Jan-27|January 27|Jan-27|1/01/2027 1:26 am|1/01/2027 1:26:03 am|01:26|01:26:03|1:26 am|1:26:03 am
        en-ZA|2027/01/01|2027/01/01|Friday, 01 January 2027|1 January 2027|01 January 2027|27-Jan-1|January 27|Jan-27|2027/01/01 01:26|2027/01/01 01:26:03|01:26|01:26:03|1:26 am|1:26:03 am
        de-DE|01.01.2027|01.01.2027|Freitag, 1. Januar 2027|01/01/27|1. Januar 2027|27-01-01|Januar 27|Jan-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        de-AT|01.01.2027|01.01.2027|Freitag, 1. Jänner 2027|01/01/27|1. Jänner 2027|27-01-01|Jänner 27|Jän-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        de-CH|01.01.2027|01.01.2027|Freitag, 1. Januar 2027|01/01/27|1. Januar 2027|27-01-01|Januar 27|Jan-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        fr-FR|01/01/2027|01/01/2027|vendredi 1er janvier 2027|01.01.27|1er janvier 2027|1-janv.-27|janvier 27|janv.-27|01/01/2027 01:26|01/01/2027 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        fr-BE|01-01-27|01-01-27|vendredi 1er janvier 2027|01/01/2027|1er janvier 2027|1-janv.-27|janvier 27|janv.-27|01-01-27 01:26|01-01-27 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        fr-CA|2027-01-01|2027-01-01|vendredi, 1er janvier 2027|27/01/01|1er janvier 2027|27-janv.-1|janvier 27|janv.-27|2027-01-01 01:26|2027-01-01 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        fr-CH|01.01.2027|01.01.2027|vendredi, 1er janvier 2027|01/01/27|1er janvier 2027|1-janv.-27|janvier 27|janv.-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        es-ES|01/01/2027|01/01/2027|viernes, 1 de enero de 2027|01.01.27|1 de enero de 2027|1-ene.-27|enero de 2027|ene.-27|01/01/2027 1:26|01/01/2027 1:26:03|01:26|01:26:03|1:26 |1:26:03 
        es-MX|01/01/2027|01/01/2027|viernes, 1 de enero de 2027|01.01.27|1 de enero de 2027|1-ene.-27|enero de 2027|ene.-27|01/01/2027 01:26 a. m.|01/01/2027 01:26:03 a. m.|01:26|01:26:03|1:26 a. m.|1:26:03 a. m.
        es-AR|1/1/2027|1/1/2027|viernes, 1 de enero de 2027|1.1.27|1 de enero de 2027|1-ene-27|enero de 2027|ene-27|1/1/2027 01:26|1/1/2027 01:26:03|01:26|01:26:03|1:26 a. m.|1:26:03 a. m.
        es-CL|01-01-2027|01-01-2027|viernes, 1 de enero de 2027|01/01/27|1 de enero de 2027|1-ene.-27|enero de 2027|ene.-27|01-01-2027 1:26|01-01-2027 1:26:03|01:26|01:26:03|1:26 a. m.|1:26:03 a. m.
        es-CO|1/01/2027|1/01/2027|viernes, 1 de enero de 2027|1.01.27|1 de enero de 2027|1-ene.-27|enero de 2027|ene.-27|1/01/2027 1:26 a. m.|1/01/2027 1:26:03 a. m.|01:26|01:26:03|1:26 a. m.|1:26:03 a. m.
        it-IT|01/01/2027|01/01/2027|venerdì 1 gennaio 2027|gen. ’27|1 gennaio 2027|1-01.-27|gennaio ’27|gen-27|01/01/2027 01:26|01/01/2027 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        it-CH|01.01.2027|01.01.2027|venerdì, 1 gennaio 2027|gen. ’27|1 gennaio 2027|1-01.-27|gennaio ’27|gen-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        nl-NL|1-1-2027|1-1-2027|vrijdag 1 januari 2027|1/1/27|1 januari 2027|1-jan-27|januari ’27|jan-27|1-1-2027 01:26|1-1-2027 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        nl-BE|1/01/2027|1/01/2027|vrijdag 1 januari 2027|1.01.27|1 januari 2027|1-jan-27|januari ’27|jan-27|1/01/2027 1:26|1/01/2027 1:26:03|01:26|01:26:03|1:26 |1:26:03 
        pt-PT|01/01/2027|01/01/2027|sexta-feira, 1 de janeiro de 2027|01.01.27|1 de janeiro de 2027|1-jan-27|janeiro de 27|jan-27|01/01/2027 01:26|01/01/2027 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        pt-BR|01/01/2027|01/01/2027|sexta-feira, 1 de janeiro de 2027|01.01.27|1 de janeiro de 2027|1-jan-27|janeiro de 27|jan-27|01/01/2027 01:26|01/01/2027 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        da-DK|01-01-2027|01-01-2027|1. januar 2027|01.01.2027|27-01-01|januar 2027|1.1.2027|01/01 2027|01-01-2027 01:26|01-01-2027 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        sv-SE|2027-01-01|2027-01-01|fredag den 1 januari 2027|27-01-01|1 januari 2027|1 jan -27|januari 2027|den 1 januari 2027|2027-01-01 01:26|27-01-01 01:26|01:26|01:26:03|1.26 |1.26
        nb-NO|01.01.2027|01.01.2027|fredag 1. januar 2027|2027.01.01|1. januar 2027|1. jan. 2027|januar 27|1. jan.|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 a.m.|1:26:03 a.m.
        nn-NO|01.01.2027|01.01.2027|fredag 1. januar 2027|01/01/27|1. januar 2027|1-jan.-27|januar 27|jan.-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 f.m.|1:26:03 f.m.
        fi-FI|1.1.2027|1.1.2027|perjantai 1. tammikuu 2027|1/1/27|1. tammikuu 2027|1-tammik-27|tammikuu 27|tammik-27|1.1.2027 1.26|1.1.2027 1.26.03|01.26|01.26.03|1.26 ap.|1.26.03 ap.
        is-IS|1.1.2027|1.1.2027|föstudagur, 1. janúar 2027|1/1/27|1. janúar 2027|1-jan.-27|janúar 27|jan.-27|1.1.2027 01:26|1.1.2027 01:26:03|01:26|01:26:03|1:26 f.h.|1:26:03 f.h.
        et-EE|01.01.2027|01.01.2027|reede, 1. jaanuar 2027|01/01/27|1. jaanuar 2027|1-jaan-27|jaanuar 27|jaan-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        lv-LV|01.01.2027|01.01.2027|piektdiena, 2027. gada 1. janvāris|01/01/27|2027. gada 1. janvāris|1-janv.-27|27 janvāris|janv.-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 priekšp.|1:26:03 priekšp.
        lt-LT|2027-01-01|2027-01-01|2027 m. sausio 1 d., penktadienis|27/01/01|2027 m. sausio 1 d.|27-saus.-1|27 m. sausis|saus.-27|2027-01-01 01:26|2027-01-01 01:26:03|01:26|01:26:03|1:26 priešpiet|1:26:03 priešpiet
        pl-PL|1.01.2027|1.01.2027|piątek, 1 stycznia 2027|1/01/27|1 stycznia 2027|1-sty-27|styczeń 27|sty-27|1.01.2027 01:26|1.01.2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        cs-CZ|01.01.2027|01.01.2027|pátek 1. ledna 2027|01/01/27|1. ledna 2027|1-led-27|leden ’27|led-27|01.01.2027 1:26|01.01.2027 1:26:03|01:26|01:26:03|1:26 dop.|1:26:03 dop.
        sk-SK|1. 1. 2027|1. 1. 2027|piatok 1. januára 2027|1/1/27|1. januára 2027|1-jan-27|január 27|jan-27|1. 1. 2027 1:26|1. 1. 2027 1:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        sl-SI|1. 01. 2027|1. 01. 2027|petek, 1. januar 2027|1/01/27|1. januar 2027|1-jan.-27|januar 27|jan.-27|1. 01. 2027 01:26|1. 01. 2027 01:26:03|01:26|01:26:03|1:26 dop.|1:26:03 dop.
        hr-HR|1.1.2027.|1.1.2027.|petak, 1. siječnja 2027.|1/1/27|1. siječnja 2027.|1-sij.-27|siječnja 27|sij.-27|1.1.2027. 1:26|1.1.2027. 1:26:03|01:26|01:26:03|1:26 |1:26:03 
        hu-HU|2027. 01. 01.|2027. 01. 01.|2027. január 1., péntek|’27 jan.|2027. január 1.|27-jan.-1|’27 január|jan.-27|2027. 01. 01. 1:26|2027. 01. 01. 1:26:03|01:26|01:26:03|de. 1:26|de. 1:26:03
        ro-RO|01.01.2027|01.01.2027|vineri, 1 ianuarie 2027|01/01/27|1 ianuarie 2027|1-ian.-27|ianuarie 27|ian.-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 a.m.|1:26:03 a.m.
        bg-BG|1.1.2027 г.|1.1.2027 г.|петък, 01 януари 2027 г.|1/1/27|01 януари 2027 г.|1-яну-27|януари 27 г|яну-27|1.1.2027 г. 1:26|1.1.2027 г. 1:26:03|01:26|01:26:03|1:26 |1:26:03 
        ru-RU|01.01.2027|01.01.2027|пятница, 1 января 2027 г.|01/01/27|1 января 2027 г.|1-янв-27|январь 27|янв-27|01.01.2027 1:26|01.01.2027 1:26:03|01:26|01:26:03|1:26 |1:26:03 
        uk-UA|01.01.2027|01.01.2027|п'ятниця, 1 січня 2027 р.|01/01/27|1 січня 2027 р.|1-січ-27|січень 27 р|січ-27|01.01.2027 1:26|01.01.2027 1:26:03|01:26|01:26:03|1:26 |1:26:03 
        be-BY|01.01.27|01.01.27|пятніца, 1 студзеня 2027|01/01/2027|1 студзеня 2027|1-студз-27|студзень 27|студз-27|01.01.27 01:26|01.01.27 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        el-GR|1/1/2027|1/1/2027|Παρασκευή, 1 Ιανουαρίου 2027|1.1.27|1 Ιανουαρίου 2027|1-Ιαν-27|Ιανουάριος 27|Ιαν-27|1/1/2027 1:26 πμ|1/1/2027 1:26:03 πμ|01:26|01:26:03|1:26 πμ|1:26:03 πμ
        tr-TR|1.01.2027|1.01.2027|1 Ocak 2027 Cuma|1/01/27|1 Ocak 2027|1-Oca-27|Ocak 27|Oca-27|1.01.2027 01:26|1.01.2027 01:26:03|01:26|01:26:03|1:26 ÖÖ|1:26:03 ÖÖ
        sq-AL|1.1.2027|1.1.2027|e premte, 1 janar 2027|1/1/27|1 janar 2027|1-jan-27|janar 27|jan-27|1.1.2027 1:26 p.d.|1.1.2027 1:26:03 p.d.|01:26|01:26:03|1:26 p.d.|1:26:03 p.d.
        ca-ES|1/1/2027|1/1/2027|divendres, 1 gener de 2027|1.1.27|1 gener de 2027|1-gen.-27|gener de 27|gen.-27|1/1/2027 1:26|1/1/2027 1:26:03|01:26|01:26:03|1:26 a. m.|1:26:03 a. m.
        eu-ES|2027/1/1|2027/1/1|2027(e)ko urtarrilaren 1(a), ostirala|27.1.1|2027(e)ko urtarrilaren 1(a)|27-urt.-1|27(e)ko urtarrila|urt.-27|2027/1/1 01:26|2027/1/1 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        gl-ES|01/01/2027|01/01/2027|venres, 1 de Xaneiro de 2027|01.01.27|1 de Xaneiro de 2027|1-Xan.-27|Xaneiro de 27|Xan.-27|01/01/2027 01:26|01/01/2027 01:26:03|01:26|01:26:03|1:26 a.m.|1:26:03 a.m.
        ga-IE|01/01/2027|01/01/2027|Dé hAoine 1 Eanáir 2027|01.01.27|1 Eanáir 2027|1-Ean-27|Eanáir 27|Ean-27|01/01/2027 01:26|01/01/2027 01:26:03|01:26|01:26:03|1:26 r.n.|1:26:03 r.n.
        cy-GB|01/01/2027|01/01/2027|Dydd Gwener, 1 Ionawr 2027|01.01.27|1 Ionawr 2027|1-Ion-27|Ionawr 27|Ion-27|01/01/2027 01:26|01/01/2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        lb-LU|01.01.27|01.01.27|Freideg, 1. Januar 2027|01/01/2027|1. Januar 2027|1-Jan-27|Januar 27|Jan-27|01.01.27 01:26|01.01.27 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        ja-JP|01.01.2027|01.01.2027|Freitag, 1. Januar 2027|令和9年1月1日|2027年1月1日|x|x|令和九年一月一日|27/1/1 1時26分|x|x|01:26:03|1:26 |1時26分3秒
        zh-CN|01.01.2027|01.01.2027|2027年1月1日|x|x|x|x|x|x|x|01:26|01:26:03|上午1时26分|上午1时26分3秒
        zh-TW|01.01.2027|01.01.2027|2027年1月1日|x|x|x|x|x|x|x|01:26|01:26:03|1:26 |x
        zh-HK|01.01.2027|01.01.2027|2027年1月1日|x|x|x|x|x|x|x|01:26|x|1:26 |x
        ko-KR|01.01.2027|01.01.2027|2027년 1월 1일 금요일|x|x|x|x|단기 4360년 1월|01.01.2027 01:26|x|01:26|01:26:03|오전 1시 26분|오전 1시 26분 3초
        vi-VN|01/01/2027|01/01/2027|Thứ Sáu, 01 Tháng Giêng 2027|01 Tháng Giêng 2027|01/01/27|1-Thg1-27|1-Tháng Giêng-27|Thg1-27|01/01/2027 1:26 SA|01/01/2027 1:26:03 SA|1:26 SA|1:26:03 SA|01:26|01:26:03
        id-ID|01/01/2027|01/01/2027|Jumat, 01 Januari 2027|01.01.27|01 Januari 2027|1-Jan-27|Januari 27|Jan-27|01/01/2027 01.26|01/01/2027 01.26.03|01.26|01.26.03|1.26 AM|1.26.03 AM
        ms-MY|1/01/2027|1/01/2027|Jumaat, 1 Januari 2027|1.01.27|1 Januari 2027|1-Jan-27|Januari 27|Jan-27|1/01/2027 1:26 PG|1/01/2027 1:26:03 PG|01:26|01:26:03|1:26 PG|1:26:03 PG
        th-TH|01/01/70|01/01/70|วันศุกร์ที่ 1 มกราคม พ.ศ. 2570|1 มกราคม 2570|01 ม.ค. 70|มกราคม 70|01/01/70 01:26 น.|01/01/70 01:26:03 น.|๐๑/๐๑/๗๐|วันศุกร์ที่ ๑ มกราคม พ.ศ. ๒๕๗๐|๑ มกราคม ๒๕๗๐|๑ ม.ค. ๗๐|๐๑/๐๑/๗๐ ๐๑:๒๖ น.|๐๑/๐๑/๒๕๗๐ ๐๑:๒๖:๐๓ น.
        hi-IN|शुक्रवार, 11 पौसा 1948|शुक्रवार, 11 पौसा 1948|11 पौसा 1948|११/१०/१९४८|11-पौसा-1948|११ पौसा. १९४८|११/१०/४८ १:२६|१:२६ पूर्वाह्न|०१/०१/२७|शुक्रवार, 1 जनवरी 2027|1-जनवरी-2027|जनवरी-२७|०१/०१/२७ १:२६|१:२६:०३ पूर्वाह्न
        ar-SA|23/07/1448|23/07/1448|الجمعة، 23 رجب، 1448|23 رجب، 1448|23/07/48|1448-07-23|23-رجب-48|23 رجب 1448|01 كانون الثاني، 27|1 كانون الثاني 2027|الجمعة، 01 كانون الثاني، 2027|كانون الثاني-27|01/01/2027 01:26 ص|1-كانون الثاني-27
        ar-EG|23/07/1448|23/07/1448|الجمعة، 23 رجب، 1448|23 رجب، 1448|23/07/48|1448-07-23|23-رجب-48|23 رجب 1448|01 كانون الثاني، 27|1 كانون الثاني 2027|الجمعة، 01 كانون الثاني، 2027|كانون الثاني-27|01/01/2027 01:26 ص|1-كانون الثاني-27
        he-IL|כ"ב/טבת/תשפ"ז|כ"ב/טבת/תשפ"ז|יום שישי כ"ב טבת תשפ"ז|כ"ב טבת תשפ"ז|כ"ב.טבת.תשפ"ז|כ"ב/טבת/תשפ"ז 01:26|כ"ב-טבת-תשפ"ז|כ"ב/טבת/תשפ"ז 01:26:03|01 ינואר 27|1 ינואר, 2027|ינואר 27|יום שישי 01 ינואר 2027|01/01/2027 01:26|01.01.2027
        fa-IR|23/07/1448|23/07/1448|جمعه، 23 رجب 1448|23 رجب 1448|23/07/48|1448-07-23|23-رجب-48|23،07،48|01 ژانويه 27|01،01،27|جمعه، 01 ژانويه 2027|ژانويه-27|01/01/2027 01:26 ق،ظ|1-ژانويه-27
        ur-PK|23/07/1448|23/07/1448|جمعه، 23 رجب، 1448|23 رجب، 1448|23/07/48|1448-07-23|23-رجب-48|23،07،48|01 جنوری، 27|01،01،27|جمعه، 01 جنوری، 2027|جنوری-27|01/01/2027 1:26 صبح|1-جنوری-27
        ka-GE|01.01.2027|01.01.2027|პარასკევი, 01 იანვარი, 2027|01/01/27|01 იანვარი, 2027|1-იან-27|იანვარი 27|იან-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        hy-AM|01.01.2027|01.01.2027|Ուրբաթ, 1 Հունվար, 2027|01/01/27|1 Հունվար, 2027|1-Հնվ-27|Հունվար 27|Հնվ-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 |1:26:03 
        kk-KZ|01.01.2027|01.01.2027|2027 ж. 1 Қаңтар, жұма|01/01/27|2027 ж. 1 Қаңтар|1-қаң.-27|27 Қаңтар|қаң.-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        az-Latn-AZ|01.01.2027|01.01.2027|1 yanvar 2027, cümə|01/01/27|1 yanvar 2027|1-yan-27|yanvar 27|yan-27|01.01.2027 01:26|01.01.2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        mk-MK|1.1.2027|1.1.2027|петок, 1 јануари 2027|1/1/27|1 јануари 2027|1-јан.-27|јануари 27|јан.-27|1.1.2027 01:26|1.1.2027 01:26:03|01:26|01:26:03|1:26 претпл.|1:26:03 претпл.
        sr-Latn-RS|1.1.2027.|1.1.2027.|petak, 1. januar 2027.|1/1/27|1. januar 2027.|1-jan-27|januar 27|jan-27|1.1.2027. 01:26|1.1.2027. 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        bs-Latn-BA|1. 1. 2027.|1. 1. 2027.|petak, 1. januar 2027.|1/1/27|1. januar 2027.|1-jan-27|januar 27|jan-27|1. 1. 2027. 01:26|1. 1. 2027. 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        af-ZA|2027-01-01|2027-01-01|Vrydag 01 Januarie 2027|27/01/01|01 Januarie 2027|27-Jan.-1|Januarie 27|Jan.-27|2027-01-01 01:26|2027-01-01 01:26:03|01:26|01:26:03|1:26 vm.|1:26:03 vm.
        sw-KE|01/01/2027|01/01/2027|Ijumaa, 1 Januari 2027|01.01.27|1 Januari 2027|1-Jan-27|Januari 27|Jan-27|01/01/2027 01:26|01/01/2027 01:26:03|01:26|01:26:03|1:26 AM|1:26:03 AM
        """;

    /// <summary>Months as Word's fields write them: by themselves, short and beside a day.</summary>
    const string Months = """
        en-US|MMMM|January|February|March|April|May|June|July|August|September|October|November|December
        en-US|MMM|Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec
        en-US|d MMMM|1 January|1 February|1 March|1 April|1 May|1 June|1 July|1 August|1 September|1 October|1 November|1 December
        de-DE|MMMM|Januar|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember
        de-DE|MMM|Jan|Feb|Mrz|Apr|Mai|Jun|Jul|Aug|Sep|Okt|Nov|Dez
        de-DE|d MMMM|1 Januar|1 Februar|1 März|1 April|1 Mai|1 Juni|1 Juli|1 August|1 September|1 Oktober|1 November|1 Dezember
        de-AT|MMMM|Jänner|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember
        de-AT|MMM|Jän|Feb|Mär|Apr|Mai|Jun|Jul|Aug|Sep|Okt|Nov|Dez
        de-AT|d MMMM|1 Jänner|1 Februar|1 März|1 April|1 Mai|1 Juni|1 Juli|1 August|1 September|1 Oktober|1 November|1 Dezember
        fr-FR|MMMM|janvier|février|mars|avril|mai|juin|juillet|août|septembre|octobre|novembre|décembre
        fr-FR|MMM|janv.|févr.|mars|avr.|mai|juin|juil.|août|sept.|oct.|nov.|déc.
        fr-FR|d MMMM|1er janvier|1er février|1er mars|1er avril|1er mai|1er juin|1er juillet|1er août|1er septembre|1er octobre|1er novembre|1er décembre
        es-ES|MMMM|enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre
        es-ES|MMM|ene.|feb.|mar.|abr.|may.|jun.|jul.|ago.|sep.|oct.|nov.|dic.
        es-ES|d MMMM|1 enero|1 febrero|1 marzo|1 abril|1 mayo|1 junio|1 julio|1 agosto|1 septiembre|1 octubre|1 noviembre|1 diciembre
        it-IT|MMMM|gennaio|febbraio|marzo|aprile|maggio|giugno|luglio|agosto|settembre|ottobre|novembre|dicembre
        it-IT|MMM|gen|feb|mar|apr|mag|giu|lug|ago|set|ott|nov|dic
        it-IT|d MMMM|1 gennaio|1 febbraio|1 marzo|1 aprile|1 maggio|1 giugno|1 luglio|1 agosto|1 settembre|1 ottobre|1 novembre|1 dicembre
        nl-NL|MMMM|januari|februari|maart|april|mei|juni|juli|augustus|september|oktober|november|december
        nl-NL|MMM|jan|feb|mrt|apr|mei|jun|jul|aug|sep|okt|nov|dec
        nl-NL|d MMMM|1 januari|1 februari|1 maart|1 april|1 mei|1 juni|1 juli|1 augustus|1 september|1 oktober|1 november|1 december
        pt-PT|MMMM|janeiro|fevereiro|março|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro
        pt-PT|MMM|jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez
        pt-PT|d MMMM|1 janeiro|1 fevereiro|1 março|1 abril|1 maio|1 junho|1 julho|1 agosto|1 setembro|1 outubro|1 novembro|1 dezembro
        da-DK|MMMM|januar|februar|marts|april|maj|juni|juli|august|september|oktober|november|december
        da-DK|MMM|jan|feb|mar|apr|maj|jun|jul|aug|sep|okt|nov|dec
        da-DK|d MMMM|1 januar|1 februar|1 marts|1 april|1 maj|1 juni|1 juli|1 august|1 september|1 oktober|1 november|1 december
        sv-SE|MMMM|januari|februari|mars|april|maj|juni|juli|augusti|september|oktober|november|december
        sv-SE|MMM|jan|feb|mar|apr|maj|jun|jul|aug|sep|okt|nov|dec
        sv-SE|d MMMM|1 januari|1 februari|1 mars|1 april|1 maj|1 juni|1 juli|1 augusti|1 september|1 oktober|1 november|1 december
        nb-NO|MMMM|januar|februar|mars|april|mai|juni|juli|august|september|oktober|november|desember
        nb-NO|MMM|jan|feb|mar|apr|mai|jun|jul|aug|sep|okt|nov|des
        nb-NO|d MMMM|1 januar|1 februar|1 mars|1 april|1 mai|1 juni|1 juli|1 august|1 september|1 oktober|1 november|1 desember
        nn-NO|MMMM|januar|februar|mars|april|mai|juni|juli|august|september|oktober|november|desember
        nn-NO|MMM|jan.|feb.|mars|apr.|mai|juni|juli|aug.|sep.|okt.|nov.|des.
        nn-NO|d MMMM|1 januar|1 februar|1 mars|1 april|1 mai|1 juni|1 juli|1 august|1 september|1 oktober|1 november|1 desember
        fi-FI|MMMM|tammikuu|helmikuu|maaliskuu|huhtikuu|toukokuu|kesäkuu|heinäkuu|elokuu|syyskuu|lokakuu|marraskuu|joulukuu
        fi-FI|MMM|tammi|helmi|maalis|huhti|touko|kesä|heinä|elo|syys|loka|marras|joulu
        fi-FI|d MMMM|1 tammikuu|1 helmikuu|1 maaliskuu|1 huhtikuu|1 toukokuu|1 kesäkuu|1 heinäkuu|1 elokuu|1 syyskuu|1 lokakuu|1 marraskuu|1 joulukuu
        is-IS|MMMM|janúar|febrúar|mars|apríl|maí|júní|júlí|ágúst|september|október|nóvember|desember
        is-IS|MMM|jan.|feb.|mar.|apr.|maí|jún.|júl.|ágú.|sep.|okt.|nóv.|des.
        is-IS|d MMMM|1 janúar|1 febrúar|1 mars|1 apríl|1 maí|1 júní|1 júlí|1 ágúst|1 september|1 október|1 nóvember|1 desember
        et-EE|MMMM|jaanuar|veebruar|märts|aprill|mai|juuni|juuli|august|september|oktoober|november|detsember
        et-EE|MMM|jaan|veebr|märts|apr|mai|juuni|juuli|aug|sept|okt|nov|dets
        et-EE|d MMMM|1 jaanuar|1 veebruar|1 märts|1 aprill|1 mai|1 juuni|1 juuli|1 august|1 september|1 oktoober|1 november|1 detsember
        lv-LV|MMMM|janvāris|februāris|marts|aprīlis|maijs|jūnijs|jūlijs|augusts|septembris|oktobris|novembris|decembris
        lv-LV|MMM|janv.|febr.|marts|apr.|maijs|jūn.|jūl.|aug.|sept.|okt.|nov.|dec.
        lv-LV|d MMMM|1 janvāris|1 februāris|1 marts|1 aprīlis|1 maijs|1 jūnijs|1 jūlijs|1 augusts|1 septembris|1 oktobris|1 novembris|1 decembris
        lt-LT|MMMM|sausis|vasaris|kovas|balandis|gegužė|birželis|liepa|rugpjūtis|rugsėjis|spalis|lapkritis|gruodis
        lt-LT|MMM|saus.|vas.|kov.|bal.|geg.|birž.|liep.|rugp.|rugs.|spal.|lapkr.|gruod.
        lt-LT|d MMMM|1 sausio|1 vasario|1 kovo|1 balandžio|1 gegužės|1 birželio|1 liepos|1 rugpjūčio|1 rugsėjo|1 spalio|1 lapkričio|1 gruodžio
        pl-PL|MMMM|styczeń|luty|marzec|kwiecień|maj|czerwiec|lipiec|sierpień|wrzesień|październik|listopad|grudzień
        pl-PL|MMM|sty|lut|mar|kwi|maj|cze|lip|sie|wrz|paź|lis|gru
        pl-PL|d MMMM|1 stycznia|1 lutego|1 marca|1 kwietnia|1 maja|1 czerwca|1 lipca|1 sierpnia|1 września|1 października|1 listopada|1 grudnia
        cs-CZ|MMMM|leden|únor|březen|duben|květen|červen|červenec|srpen|září|říjen|listopad|prosinec
        cs-CZ|MMM|led|úno|bře|dub|kvě|čvn|čvc|srp|zář|říj|lis|pro
        cs-CZ|d MMMM|1 ledna|1 února|1 března|1 dubna|1 května|1 června|1 července|1 srpna|1 září|1 října|1 listopadu|1 prosince
        sk-SK|MMMM|január|február|marec|apríl|máj|jún|júl|august|september|október|november|december
        sk-SK|MMM|jan|feb|mar|apr|máj|jún|júl|aug|sep|okt|nov|dec
        sk-SK|d MMMM|1 januára|1 februára|1 marca|1 apríla|1 mája|1 júna|1 júla|1 augusta|1 septembra|1 októbra|1 novembra|1 decembra
        sl-SI|MMMM|januar|februar|marec|april|maj|junij|julij|avgust|september|oktober|november|december
        sl-SI|MMM|jan.|feb.|mar.|apr.|maj|jun.|jul.|avg.|sep.|okt.|nov.|dec.
        sl-SI|d MMMM|1 januar|1 februar|1 marec|1 april|1 maj|1 junij|1 julij|1 avgust|1 september|1 oktober|1 november|1 december
        hr-HR|MMMM|siječnja|veljače|ožujka|travnja|svibnja|lipnja|srpnja|kolovoza|rujna|listopada|studenog|prosinca
        hr-HR|MMM|sij.|vlj.|ožu.|tra.|svi.|lip.|srp.|kol.|ruj.|lis.|stu.|pro.
        hr-HR|d MMMM|1 siječnja|1 veljače|1 ožujka|1 travnja|1 svibnja|1 lipnja|1 srpnja|1 kolovoza|1 rujna|1 listopada|1 studenog|1 prosinca
        hu-HU|MMMM|január|február|március|április|május|június|július|augusztus|szeptember|október|november|december
        hu-HU|MMM|jan.|febr.|márc.|ápr.|máj.|jún.|júl.|aug.|szept.|okt.|nov.|dec.
        hu-HU|d MMMM|1 január|1 február|1 március|1 április|1 május|1 június|1 július|1 augusztus|1 szeptember|1 október|1 november|1 december
        ro-RO|MMMM|ianuarie|februarie|martie|aprilie|mai|iunie|iulie|august|septembrie|octombrie|noiembrie|decembrie
        ro-RO|MMM|ian.|feb.|mar.|apr.|mai|iun.|iul.|aug.|sept.|oct.|nov.|dec.
        ro-RO|d MMMM|1 ianuarie|1 februarie|1 martie|1 aprilie|1 mai|1 iunie|1 iulie|1 august|1 septembrie|1 octombrie|1 noiembrie|1 decembrie
        bg-BG|MMMM|януари|февруари|март|април|май|юни|юли|август|септември|октомври|ноември|декември
        bg-BG|MMM|яну|фев|мар|апр|май|юни|юли|авг|сеп|окт|ное|дек
        bg-BG|d MMMM|1 януари|1 февруари|1 март|1 април|1 май|1 юни|1 юли|1 август|1 септември|1 октомври|1 ноември|1 декември
        ru-RU|MMMM|январь|февраль|март|апрель|май|июнь|июль|август|сентябрь|октябрь|ноябрь|декабрь
        ru-RU|MMM|янв|фев|мар|апр|май|июн|июл|авг|сен|окт|ноя|дек
        ru-RU|d MMMM|1 января|1 февраля|1 марта|1 апреля|1 мая|1 июня|1 июля|1 августа|1 сентября|1 октября|1 ноября|1 декабря
        uk-UA|MMMM|січень|лютий|березень|квітень|травень|червень|липень|серпень|вересень|жовтень|листопад|грудень
        uk-UA|MMM|січ|лют|бер|кві|тра|чер|лип|сер|вер|жов|лис|гру
        uk-UA|d MMMM|1 січня|1 лютого|1 березня|1 квітня|1 травня|1 червня|1 липня|1 серпня|1 вересня|1 жовтня|1 листопада|1 грудня
        el-GR|MMMM|Ιανουάριος|Φεβρουάριος|Μάρτιος|Απρίλιος|Μάιος|Ιούνιος|Ιούλιος|Αύγουστος|Σεπτέμβριος|Οκτώβριος|Νοέμβριος|Δεκέμβριος
        el-GR|MMM|Ιαν|Φεβ|Μαρ|Απρ|Μαϊ|Ιουν|Ιουλ|Αυγ|Σεπ|Οκτ|Νοε|Δεκ
        el-GR|d MMMM|1 Ιανουαρίου|1 Φεβρουαρίου|1 Μαρτίου|1 Απριλίου|1 Μαΐου|1 Ιουνίου|1 Ιουλίου|1 Αυγούστου|1 Σεπτεμβρίου|1 Οκτωβρίου|1 Νοεμβρίου|1 Δεκεμβρίου
        tr-TR|MMMM|Ocak|Şubat|Mart|Nisan|Mayıs|Haziran|Temmuz|Ağustos|Eylül|Ekim|Kasım|Aralık
        tr-TR|MMM|Oca|Şub|Mar|Nis|May|Haz|Tem|Ağu|Eyl|Eki|Kas|Ara
        tr-TR|d MMMM|1 Ocak|1 Şubat|1 Mart|1 Nisan|1 Mayıs|1 Haziran|1 Temmuz|1 Ağustos|1 Eylül|1 Ekim|1 Kasım|1 Aralık
        sq-AL|MMMM|janar|shkurt|mars|prill|maj|qershor|korrik|gusht|shtator|tetor|nëntor|dhjetor
        sq-AL|MMM|jan|shk|mar|pri|maj|qer|korr|gush|sht|tet|nën|dhj
        sq-AL|d MMMM|1 janar|1 shkurt|1 mars|1 prill|1 maj|1 qershor|1 korrik|1 gusht|1 shtator|1 tetor|1 nëntor|1 dhjetor
        ca-ES|MMMM|gener|febrer|març|abril|maig|juny|juliol|agost|setembre|octubre|novembre|desembre
        ca-ES|MMM|gen.|febr.|març|abr.|maig|juny|jul.|ag.|set.|oct.|nov.|des.
        ca-ES|d MMMM|1 gener|1 febrer|1 març|1 abril|1 maig|1 juny|1 juliol|1 agost|1 setembre|1 octubre|1 novembre|1 desembre
        eu-ES|MMMM|urtarrila|otsaila|martxoa|apirila|maiatza|ekaina|uztaila|abuztua|iraila|urria|azaroa|abendua
        eu-ES|MMM|urt.|ots.|mar.|api.|mai.|eka.|uzt.|abu.|ira.|urr.|aza.|abe.
        eu-ES|d MMMM|1 urtarrila|1 otsaila|1 martxoa|1 apirila|1 maiatza|1 ekaina|1 uztaila|1 abuztua|1 iraila|1 urria|1 azaroa|1 abendua
        gl-ES|MMMM|Xaneiro|Febreiro|Marzo|Abril|Maio|Xuño|Xullo|Agosto|Setembro|Outubro|Novembro|Decembro
        gl-ES|MMM|Xan.|Feb.|Mar.|Abr.|Maio|Xuño|Xul.|Ago.|Set.|Out.|Nov.|Dec.
        gl-ES|d MMMM|1 Xaneiro|1 Febreiro|1 Marzo|1 Abril|1 Maio|1 Xuño|1 Xullo|1 Agosto|1 Setembro|1 Outubro|1 Novembro|1 Decembro
        hy-AM|MMMM|Հունվար|Փետրվար|Մարտ|Ապրիլ|Մայիս|Հունիս|Հուլիս|Օգոստոս|Սեպտեմբեր|Հոկտեմբեր|Նոյեմբեր|Դեկտեմբեր
        hy-AM|MMM|Հնվ|Փտվ|Մրտ|Ապր|Մյս|Հնս|Հլս|Օգս|Սպտ|Հկտ|Նյմ|Դկտ
        hy-AM|d MMMM|1 Հունվար|1 Փետրվար|1 Մարտ|1 Ապրիլ|1 Մայիս|1 Հունիս|1 Հուլիս|1 Օգոստոս|1 Սեպտեմբեր|1 Հոկտեմբեր|1 Նոյեմբեր|1 Դեկտեմբեր
        kk-KZ|MMMM|Қаңтар|Ақпан|Наурыз|Сәуір|Мамыр|Маусым|Шілде|Тамыз|Қыркүйек|Қазан|Қараша|Желтоқсан
        kk-KZ|MMM|қаң.|ақп.|нау.|сәу.|мам.|мау.|шіл.|там.|қыр.|қаз.|қар.|жел.
        kk-KZ|d MMMM|1 Қаңтар|1 Ақпан|1 Наурыз|1 Сәуір|1 Мамыр|1 Маусым|1 Шілде|1 Тамыз|1 Қыркүйек|1 Қазан|1 Қараша|1 Желтоқсан
        ja-JP|MMMM|1月|2月|3月|4月|5月|6月|7月|8月|9月|10月|11月|12月
        ja-JP|MMM|1|2|3|4|5|6|7|8|9|10|11|12
        ja-JP|d MMMM|1 1月|1 2月|1 3月|1 4月|1 5月|1 6月|1 7月|1 8月|1 9月|1 10月|1 11月|1 12月
        zh-CN|MMMM|一月|二月|三月|四月|五月|六月|七月|八月|九月|十月|十一月|十二月
        zh-CN|MMM|1月|2月|3月|4月|5月|6月|7月|8月|9月|10月|11月|12月
        zh-CN|d MMMM|1 一月|1 二月|1 三月|1 四月|1 五月|1 六月|1 七月|1 八月|1 九月|1 十月|1 十一月|1 十二月
        ko-KR|MMMM|1월|2월|3월|4월|5월|6월|7월|8월|9월|10월|11월|12월
        ko-KR|MMM|1|2|3|4|5|6|7|8|9|10|11|12
        ko-KR|d MMMM|1 1월|1 2월|1 3월|1 4월|1 5월|1 6월|1 7월|1 8월|1 9월|1 10월|1 11월|1 12월
        """;
}
