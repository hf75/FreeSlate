using System.Globalization;

namespace FreeSlate.Xlsx;

/// <summary>
/// Widths that Windows fits to the pixel grid by a font's own instructions and that neither a list in the font nor
/// rounding gives: digits of Calibri at eleven points are seven pixels wide where the outlines say 7.6. Measured from
/// Windows for the fonts workbooks use most, at the sizes from 8 to 36 points a spreadsheet offers, for the characters
/// of Latin-1 and Windows-1252; every other character is the width the font's file gives.
/// </summary>
static class FittedWidths
{
    static readonly Lazy<Dictionary<(string Family, int Size), string>> Lists = new(Read);
    static readonly System.Collections.Concurrent.ConcurrentDictionary<(string Family, int Size), Dictionary<char, int>?> Known = new();

    /// <summary>The characters of a font that are of another width than its file says; null for none.</summary>
    public static Dictionary<char, int>? Of(string family, bool bold, bool italic, int pixels) => Known.GetOrAdd((family.ToLowerInvariant(), Key(bold, italic, pixels)), static key =>
    {
        if (!Lists.Value.TryGetValue(key, out var list))
            return null;
        var widths = new Dictionary<char, int>();
        foreach (var entry in list.Split(' '))
        {
            var equals = entry.LastIndexOf('=');
            var width = int.Parse(entry.AsSpan(equals + 1), NumberStyles.None, CultureInfo.InvariantCulture);
            // A space stands as ␣, for spaces part the entries.
            foreach (var character in entry.AsSpan(0, equals))
                widths[character == '␣' ? ' ' : character] = width;
        }
        return widths;
    });

    static int Key(bool bold, bool italic, int pixels) => pixels * 4 + (bold ? 2 : 0) + (italic ? 1 : 0);

    static Dictionary<(string Family, int Size), string> Read()
    {
        var lists = new Dictionary<(string Family, int Size), string>();
        foreach (var line in Table.Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            // The font's name, its style (b, i) with its size in pixels, and the characters of each width.
            var colon = line.IndexOf(": ", StringComparison.Ordinal);
            var space = line.LastIndexOf(' ', colon - 1);
            var style = line.AsSpan(space + 1, colon - space - 1);
            var size = style.TrimStart("bi");
            lists[(line[..space], Key(style.Contains('b'), style.Contains('i'), int.Parse(size, NumberStyles.None, CultureInfo.InvariantCulture)))] = line[(colon + 2)..];
        }
        return lists;
    }

    const string Table = """
        calibri 11: sš=5 aeàáâãäåèéêë=6
        calibri 12: I`ilÌÍÎÏ=4 ksš=6 abdehnopquàáâãäåèéêëñòóôõöùúûü=7 DHÐ=8
        calibri 13: IijlÌÍÎÏ=4 csçš=6 AaÀÁÂÃÄÅàáâãäå=7
        calibri 14: ,‚‘’=4 ¨=6
        calibri 15: il=4 $0123456789x£¥€=7 eèéêë=8 UÙÚÛÜ=9 M=12
        calibri 16: r=5 sš=7 ZŽ=8 m=12 M=13
        calibri 19: IÌÍÎÏ=6 sš=8
        calibri 21: …=15
        calibri 24: aàáâãäå=12 NÑ=16
        calibri 35: ½=24
        calibri 37: OÒÓÔÕÖ=25 —=34
        calibri b13: L=6
        calibri b15: $0123456789£¥€=7
        calibri b19: ¼=13
        calibri b24: %=18
        calibri b35: œ=30
        calibri b37: —=34
        calibri i12: `=4 Ð=8 m=10
        calibri i14: ,‚‘’=4 ¨=6
        calibri i15: $0123456789x£¥€=7
        calibri i16: ZŽ=8
        calibri i19: yýÿ=9 Ø=13
        calibri i21: SŠ=10
        calibri i35: ½=24
        calibri i37: v=17 —=34
        calibri bi13: L=6
        calibri bi15: $0123456789£¥€=7
        calibri bi19: ¼=13
        calibri bi24: %=18
        calibri bi29: SŠ=14
        calibri bi37: —=34
        calibri light 12: ¼=8 m=10
        calibri light 14: BCÇ=8 D=9
        calibri light 19: ª=8
        calibri light 21: W=19
        calibri light 29: ¯=12 M=25
        calibri light 35: ¹=9
        calibri light 37: —=34
        calibri light b12: ¼=9 m=11
        calibri light b14: BCÇ=9 D=10
        calibri light b19: ª=9
        calibri light b21: W=20
        calibri light b29: ¯=13 M=26
        calibri light b35: ¹=10
        calibri light b37: —=35
        calibri light i12: ¼=8
        calibri light i14: B=8 D=9 æ=11
        calibri light i21: W=19
        calibri light i29: ¯=12 M=25
        calibri light i35: ¹=9
        calibri light i37: —=34
        calibri light bi11: ª=6 agàáâãäå=7
        calibri light bi12: µ=7 ¼=9
        calibri light bi13: cç=6 ª=7 agàáâãäå=8 OÒÓÔÕÖØ=9
        calibri light bi14: µ=8 B=9 D=10 œ=12
        calibri light bi15: v=7 agàáâãäå=9 æ=12 œ=13
        calibri light bi16: r=6 ª=8 CµÇ=9 œ=14
        calibri light bi19: r=7 SªŠ=9 agàáâãäå=11 Q=13 æ=15 œ=16
        calibri light bi21: SªŠ=10 agàáâãäå=12 m=17 œ=18 W=20
        calibri light bi24: vyªýÿ=11 eèéêë=12 agoàáâãäåòóôõö=13 æ=19
        calibri light bi27: agµàáâãäå=15 OÒÓÔÕÖØ=18 æ=21 œ=23
        calibri light bi29: ª¯=13 CagµÇàáâãäå=16 œ=25 M=26
        calibri light bi32: cç=14 ª=15 eèéêë=16 abdghnopquàáâãäåñòóôõöùúûüþ=17 æ=25 œ=27
        calibri light bi35: ¹=10 ª=16 eèéêë=17 CagÇàáâãäå=19 æ=27 m=28 œ=29
        calibri light bi37: cç=16 SªŠ=17 eèéêë=18 CagÇàáâãäå=20 Q=25 æ=29 œ=31 —=35
        calibri light bi48: r=17 ª=21 SŠ=22 eèéêë=24 abdghnopquàáâãäåñòóôõöùúûüþ=25 CµÇ=26 æ=37 œ=40
        aptos narrow 12: …=10
        aptos narrow 15: ijìíîï=4 L=6 $+0123456789<=>ES~¢£¥¬±ÈÉÊË×÷€Š=7 CaÇàáâãäå=8 GH=9
        aptos narrow 16: x=7 V=9
        aptos narrow 24: []{}=7
        aptos narrow 27: M=20
        aptos narrow 29: ijìíîï=7
        aptos narrow 35: l=9 vyýÿ=15
        aptos narrow 37: °=14
        aptos narrow 48: ,.:;=13 k=22 uùúûü=25
        aptos narrow b11: ½=9
        aptos narrow b13: ·=3
        aptos narrow b15: $+0123456789<=>~¢£¥¬±×÷€=7 DÐ=10
        aptos narrow b19: ²³¹=7 §=9 OQÒÓÔÕÖØ=13
        aptos narrow b24: Æ=21
        aptos narrow i12: {}=4
        aptos narrow i14: AÀÁÂÃÄÅ=8
        aptos narrow i15: ¢=6 $+0123456789<=>~£¥¬±×÷€=7 æ=12
        aptos narrow i24: GH=16
        aptos narrow i35: IÌÍÎÏ=9
        aptos narrow bi12: sš=6 %m=10
        aptos narrow bi13: '=3
        aptos narrow bi14: X=8
        aptos narrow bi15: ¢=6 $+0123456789<=>~£¥¬±×÷€=7
        aptos narrow bi19: ²³¹=7 P=11
        aptos narrow bi27: H=18
        aptos narrow bi35: zž=15
        aptos narrow bi37: p=20
        cambria 13: OQÒÓÔÕÖØ=9
        cambria 16: oòóôõöø=9
        cambria 19: '=5 uùúûü=11 M=16
        cambria 21: bþ=12
        cambria 27: G=17 UÙÚÛÜ=18
        cambria 48: @=43
        verdana 11: CDÇ=9 @=10
        verdana 12: szšž=7 PabdegopqÞàáâãäåèéêëòóôõöøþ=8 +<=>C¬±Ç÷=9 OQÒÓÔÕÖØ=10 mw=11 Wœ=13
        verdana 13: ilìíîï=3 "r=5 t=6 -kx|¦­=7 BFKRcç=8 *+<=>DGHNTUY¬±ÐÑÙÚÛÜÝ÷Ÿ=9 #=10 mæ=11 Æ=12 %=13
        verdana 14: ilìíîï=3 IÌÍÎÏ=5 -­=7 szšž=8 oxòóôõöø=9 H=10 M=11 m=13 W=15
        verdana 15: ilìíîï=3 IÌÍÎÏ=5 zµž=9 oòóôõöø=10 CDÇÐ=11 w=13
        verdana 16: ilìíîï=5 r=6 t=7 szšž=9 SŠ=10 YÝŸ=11 m=15 W=17
        verdana 19: ilìíîï=6
        verdana 21: IÌÍÎÏ=8 Æ=20
        verdana 24: ilìíîï=6 D=19 Æ=23
        verdana 27: ␣f=10 XZŽ=19 œ=27
        verdana 29: ilìíîï=9 IÌÍÎÏ=13
        verdana 32: Æ=31
        verdana 35: ilìíîï=9 M=30
        verdana 48: IÌÍÎÏ=21 Æ=48
        verdana b11: j=5 -r­=6 "cç“”•=7 FRTaekvxyàáâãäåèéêëðýÿ=8 #+<=>~¬±÷=9 &w=10 æ=12
        verdana b12: I[]|¦ÌÍÎÏ=6 hnuµñùúûü=8 YÝŸ=10 OQÒÓÕÖØ=11 m…=12
        verdana b13: !I[]¡ÌÍÎÏ=6 "-­°=7 Tk|¦=8 FKPRvyÞýÿ=9 CDGNU^ÇÐÑÙÚÛÜ€•=10 w©®=12 Wæ=14 …=15
        verdana b14: ilìíîï=4 “”=9 CDHNÇÐÑ€=11 @m©®™=14
        verdana b15: ilìíîï=4 cç=8 hnuµñùúûü=10 HNÑ=12 w=14 …=15 W=16
        verdana b16: ilìíîï=4 '=6 I|¦ÌÍÎÏ=8 ªº=9 k=10 µ=11 T=12 #+<=>N^~¬±Ñ÷=13 m=16 æ=17 …œ=18
        verdana b19: ␣ilìíîï=7 SŠ=14
        verdana b35: W=40
        verdana b48: M=46 Œ=55
        verdana i11: !¡=5 SkvyýÿŠ=7 &=9
        verdana i12: sš=7 #+<=>^~¬±×÷…=9
        verdana i13: ilìíîï=3 t=6 Pkx=7 ABFKRScÀÁÂÃÄÅçŠ=8 #+<=>DGHNTUY^~¬±ÐÑ×ÙÚÛÜÝ÷Ÿ=9 @W…=12 %=13
        verdana i14: IÌÍÎÏ=7 cç=8 SoòóôõöøŠ=9 …=12 m=15
        verdana i15: f=6 IÌÍÎÏ=7 k=8 µ=9 TYÝŸ=10 G=11
        verdana i16: ilìíîï=5 r=6 !t¡=7 IkÌÍÎÏ=8 *csçš=9 SŠ=10 TYÝŸ=11 …=12 w=14 Wm=15
        verdana i27: ␣f=10 XZŽ=19
        verdana i35: M=30
        verdana bi11: !j¡=5 -Lr­=6 CEÇÈÉÊË€=7 ANTaevxyÀÁÂÃÄÅÑàáâãäåèéêëýÿ=8 +<=>^~¬±×÷=9 w=10 æ=12
        verdana bi12: IJÌÍÎÏ=6 -­=7 SŠ=8 vyýÿ=9 …=12 m=14
        verdana bi13: '=5 !IJ¡ÌÍÎÏ=6 -c­ç=7 STkxŠ=8 AKPVvyÀÁÂÃÄÅýÿ=9 CNUÇÑÙÚÛÜ=10 w©®=12 æ=14 …=15
        verdana bi14: ilìíîï=4 -­=8 zž=9 K=10 HNÑ=11 @©®™=14 m=16
        verdana bi15: ilìíîï=4 -­=8 Phnuµñùúûü=10 KT=11 NÑ=12 …=15
        verdana bi16: ilìíîï=4 IÌÍÎÏ=8 k=10 KPµ=11 RT=12 +<=>N^~¬±Ñ×÷=13 m=16 æ=17 …œ=18
        verdana bi19: ␣ilìíîï=7 SŠ=14
        verdana bi35: W=40
        verdana bi48: M=46 Œ=55
        tahoma 35: SŠ=20
        tahoma i35: SŠ=20
        segoe ui 35: J=13 ¨=15
        segoe ui b14: YZÝŽŸ=9
        segoe ui b35: PÞ=22 M=34
        segoe ui i14: oòóôõöø=8
        segoe ui i35: h=20
        segoe ui bi14: ZŽ=9 ½=14
        georgia 35: Þ=22
        georgia b35: F=24 ¼½¾=38
        georgia i35: Þ=22
        georgia i48: agàáâãäå=28 ÓÖ=35
        georgia bi35: eèéêë=20 F=24 ¼½¾=38
        georgia bi48: ÌÍÎ=22
        trebuchet ms 35: bdpq=20
        trebuchet ms b35: G=24
        trebuchet ms i35: bdhpqþ=20
        trebuchet ms bi35: uµùúûü=20
        arial narrow 14: fijltìíîï=2 ZøŽ=6 #V=7 œ=10 %M=11
        arial narrow 35: „“”=11 ¶=17 #=18 %=27
        arial narrow 48: ¶=23 #=25 %=39
        arial narrow b48: ¥=21
        arial narrow i14: l=2 #SŠ=7
        arial narrow i35: #=17 %=27
        arial narrow i48: #=24 %=37
        arial narrow bi14: |=4 m®Ðæ=9
        arial narrow bi35: |¨=9 +=18
        arial narrow bi48: ¨=12 +=24
        century gothic 35: lìíîï=6 ,.:;=9 {}=10 ([=11 ¸=12 ¥±=18 +YÝ÷•Ÿ=20 v=21 UÙÚÛÜ=22 AÀÁÂÃÄÅ=25 w=28 M=31 Wm=32 …=34
        century gothic 48: j=8 i=9 lìíîï=11 t¸=15 }=16 ()=17 ]=18 *T=21 yýÿ=25 ¥=26 v•=28 YÝŸ=29 UÙÚÛÜ=30 ^=33 AVÀÁÂÃÄÅ=35 w=38 MW=45 …=49
        century gothic i35: ìíîï=6 ijl=8 :¡=9 f=10 ]{}=11 ()=12 t=13 T=14 J=15 ±=18 +Yy¥ÝýÿŸ=20 ^|¦=23 M=31 m=32
        century gothic i48: ìíîï=9 ij=11 ¡=13 ,.=14 ]=15 )f=16 (t=17 *=21 J=22 ¥=25 ÷=27 +=28 ¶=29 w=39 M=43 m=44 W=45
        century gothic bi48: ¹=15
        arial 14: I|¦=3 ª=4 !^=5 Jxzž=6 XZøŽ=8 HNUw=9 Mm=11
        arial 35: il=7 Ij=9 !¡=11 x=16 ^vyzž=17 aeo=18 ø=20 W=36
        arial 48: ijl=10 I=12 !¡=14 ^=22 y=23 v=25 T=28 Y=30 X=31 w=33 M=39 W=48
        arial b14: |¦=3 !:;¡=4 r=6 y=7 LTZßŽ=8 Aev=9 %Y=10 Mæ=13 ÆŒ=15
        arial b35: Iil=9 !:;¡¸=11 hnuy=20 A=23 B=24 O=26 w=29
        arial b48: !¡=15 :;=17 T=30 AY=33 w=39 M=41 %=42
        arial i14: ’=2 „”•=4 vx=6 k=8 w¤µ=9 m=11 W=14
        arial i35: ‘=7 I=9 ³„=11 zž=17 µ=19 M=28 W=34 @=35
        arial i48: ’=9 i‘=10 ³¹”=15 zž=22 x=23 µ=25 q¤=26 w=34 Mm=39 W=46 @=48
        arial bi14: I|¦‘=3 ]¸=4 rzž=6 sy»=7 FLdgopðøþ=8 HKNU=9 VX=10 M©®=11 æ™=13 W=14
        arial bi35: ijl=9 ]=13 u¢±=20 OQ=26 %=28 M=30 —=36
        arial bi48: I=12 )=17 ¢=28 —=49
        times new roman 14: :ijl=3 `´¸•=4 "¿=5 J^s=6 c=7 BELZŽ=8 AHKUVY=9 ¼=10 w=11 ™=13
        times new roman 35: '|¦=5 /:;\ijl=9 ¨¸=10 !-If¡­´‘’=11 "J°=13 ?cez¿„“ž=15 v«»=16 *goqxy¢=17 PÞ=20 AU=24 ®Ð=26 ™=35
        times new roman 48: '|¦=8 :ijl=12 !¡¸=14 If¨´=15 "°=18 ?¿=20 ¶=21 yzž=22 *hknov«»=23 þ=25 Þ=28 A=34 Æ=44 ™=46
        times new roman b14: !j¡=4 Is•=6 bdepq=7 EFPTZÞŽ=8 NUkw=9 GHK=10 M=12 %=15
        times new roman b35: il=9 !f¡•=11 ¨=13 zž=14 vy=17 FP=22 Bw=24 XY=26 m=27 Q=28 %M=34
        times new roman b48: •=16 ¨=18 hnu=26 ZŽ=31 B=33 w=34 KQ=38 m=41
        times new roman i14: !`¨=4 f=5 []=6 "kv=7 ¿=8 ©=10 %W=11 &=12 ™=13
        times new roman i35: '=8 j=9 !`¨²´=11 ¡=13 ]c=15 "=16 d=19 FP=20 Kw=22 ©=25 &®=26 W=27 %=28 ™=36
        times new roman i48: !(`¨³´=15 ¡=18 ]=20 #=25 Y=26 FPV=28 w=30 &=34 ©=35 ®=37 %W=39 ™=49
        times new roman bi14: I=4 %©®=11 m¾=12
        times new roman bi35: |¦=7 ³=11 !=12 ¡=13 #þ=17 %=30 ™=36
        times new roman bi48: |¦=10 ²³=15 !I=18 ~=28 Y=30 V=31 ¼=37 ¾=38 m=39 %=41
        """;
}
