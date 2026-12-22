namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The worksheet and macro functions a BIFF8 formula calls by number ([MS-XLS] 2.5.198.17 Ftab), with the least and
/// most arguments the grammar of each allows (a function of a fixed count is written as PtgFunc, without one).
/// Number 255 calls a function by name: an add-in's, a macro's or one newer than the format (see FormulaDecoder).
/// </summary>
static class FunctionTable
{
    /// <summary>Each function as "number name least most", in the order of the specification.</summary>
    static readonly string[] Entries =
    [
        "0 COUNT 1 30", "1 IF 1 3", "2 ISNA 1 1", "3 ISERROR 1 1", "4 SUM 1 30", "5 AVERAGE 1 30", "6 MIN 1 30",
        "7 MAX 1 30", "8 ROW 0 1", "9 COLUMN 0 1", "10 NA 0 0", "11 NPV 2 30", "12 STDEV 1 30", "13 DOLLAR 1 2",
        "14 FIXED 1 3", "15 SIN 1 1", "16 COS 1 1", "17 TAN 1 1", "18 ATAN 1 1", "19 PI 0 0", "20 SQRT 1 1",
        "21 EXP 1 1", "22 LN 1 1", "23 LOG10 1 1", "24 ABS 1 1", "25 INT 1 1", "26 SIGN 1 1", "27 ROUND 2 2",
        "28 LOOKUP 2 3", "29 INDEX 2 4", "30 REPT 2 2", "31 MID 3 3", "32 LEN 1 1", "33 VALUE 1 1", "34 TRUE 0 0",
        "35 FALSE 0 0", "36 AND 1 30", "37 OR 1 30", "38 NOT 1 1", "39 MOD 2 2", "40 DCOUNT 3 3", "41 DSUM 3 3",
        "42 DAVERAGE 3 3", "43 DMIN 3 3", "44 DMAX 3 3", "45 DSTDEV 3 3", "46 VAR 1 30", "47 DVAR 3 3", "48 TEXT 2 2",
        "49 LINEST 1 4", "50 TREND 1 4", "51 LOGEST 1 4", "52 GROWTH 1 4", "53 GOTO 1 1", "54 HALT 0 1",
        "55 RETURN 0 1", "56 PV 3 5", "57 FV 3 5", "58 NPER 3 5", "59 PMT 3 5", "60 RATE 3 6", "61 MIRR 3 3",
        "62 IRR 1 2", "63 RAND 0 0", "64 MATCH 2 3", "65 DATE 3 3", "66 TIME 3 3", "67 DAY 1 1", "68 MONTH 1 1",
        "69 YEAR 1 1", "70 WEEKDAY 1 2", "71 HOUR 1 1", "72 MINUTE 1 1", "73 SECOND 1 1", "74 NOW 0 0", "75 AREAS 1 1",
        "76 ROWS 1 1", "77 COLUMNS 1 1", "78 OFFSET 3 5", "79 ABSREF 2 2", "80 RELREF 2 2", "81 ARGUMENT 0 3",
        "82 SEARCH 2 3", "83 TRANSPOSE 1 1", "84 ERROR 0 2", "85 STEP 0 0", "86 TYPE 1 1", "87 ECHO 0 1",
        "88 SET.NAME 1 2", "89 CALLER 0 0", "90 DEREF 1 1", "91 WINDOWS 0 2", "92 SERIES 4 5", "93 DOCUMENTS 0 2",
        "94 ACTIVE.CELL 0 0", "95 SELECTION 0 0", "96 RESULT 0 1", "97 ATAN2 2 2", "98 ASIN 1 1", "99 ACOS 1 1",
        "100 CHOOSE 2 30", "101 HLOOKUP 3 4", "102 VLOOKUP 3 4", "103 LINKS 0 2", "104 INPUT 1 7", "105 ISREF 1 1",
        "106 GET.FORMULA 1 1", "107 GET.NAME 1 2", "108 SET.VALUE 2 2", "109 LOG 1 2", "110 EXEC 1 4", "111 CHAR 1 1",
        "112 LOWER 1 1", "113 UPPER 1 1", "114 PROPER 1 1", "115 LEFT 1 2", "116 RIGHT 1 2", "117 EXACT 2 2",
        "118 TRIM 1 1", "119 REPLACE 4 4", "120 SUBSTITUTE 3 4", "121 CODE 1 1", "122 NAMES 0 3", "123 DIRECTORY 0 1",
        "124 FIND 2 3", "125 CELL 1 2", "126 ISERR 1 1", "127 ISTEXT 1 1", "128 ISNUMBER 1 1", "129 ISBLANK 1 1",
        "130 T 1 1", "131 N 1 1", "132 FOPEN 1 2", "133 FCLOSE 1 1", "134 FSIZE 1 1", "135 FREADLN 1 1",
        "136 FREAD 2 2", "137 FWRITELN 2 2", "138 FWRITE 2 2", "139 FPOS 1 2", "140 DATEVALUE 1 1",
        "141 TIMEVALUE 1 1", "142 SLN 3 3", "143 SYD 4 4", "144 DDB 4 5", "145 GET.DEF 1 3", "146 REFTEXT 1 2",
        "147 TEXTREF 1 2", "148 INDIRECT 1 2", "149 REGISTER 1 30", "150 CALL 1 30", "151 ADD.BAR 0 1",
        "152 ADD.MENU 2 4", "153 ADD.COMMAND 3 5", "154 ENABLE.COMMAND 4 5", "155 CHECK.COMMAND 4 5",
        "156 RENAME.COMMAND 4 5", "157 SHOW.BAR 0 1", "158 DELETE.MENU 2 3", "159 DELETE.COMMAND 3 4",
        "160 GET.CHART.ITEM 1 3", "161 DIALOG.BOX 1 1", "162 CLEAN 1 1", "163 MDETERM 1 1", "164 MINVERSE 1 1",
        "165 MMULT 2 2", "166 FILES 0 2", "167 IPMT 4 6", "168 PPMT 4 6", "169 COUNTA 1 30", "170 CANCEL.KEY 0 2",
        "171 FOR 3 4", "172 WHILE 1 1", "173 BREAK 0 0", "174 NEXT 0 0", "175 INITIATE 2 2", "176 REQUEST 2 2",
        "177 POKE 3 3", "178 EXECUTE 2 2", "179 TERMINATE 1 1", "180 RESTART 0 1", "181 HELP 0 1", "182 GET.BAR 0 4",
        "183 PRODUCT 1 30", "184 FACT 1 1", "185 GET.CELL 1 2", "186 GET.WORKSPACE 1 1", "187 GET.WINDOW 1 2",
        "188 GET.DOCUMENT 1 2", "189 DPRODUCT 3 3", "190 ISNONTEXT 1 1", "191 GET.NOTE 0 3", "192 NOTE 0 4",
        "193 STDEVP 1 30", "194 VARP 1 30", "195 DSTDEVP 3 3", "196 DVARP 3 3", "197 TRUNC 1 2", "198 ISLOGICAL 1 1",
        "199 DCOUNTA 3 3", "200 DELETE.BAR 1 1", "201 UNREGISTER 1 1", "204 USDOLLAR 1 2", "205 FINDB 2 3",
        "206 SEARCHB 2 3", "207 REPLACEB 4 4", "208 LEFTB 1 2", "209 RIGHTB 1 2", "210 MIDB 3 3", "211 LENB 1 1",
        "212 ROUNDUP 2 2", "213 ROUNDDOWN 2 2", "214 ASC 1 1", "215 DBCS 1 1", "216 RANK 2 3", "219 ADDRESS 2 5",
        "220 DAYS360 2 3", "221 TODAY 0 0", "222 VDB 5 7", "223 ELSE 0 0", "224 ELSE.IF 1 1", "225 END.IF 0 0",
        "226 FOR.CELL 1 3", "227 MEDIAN 1 30", "228 SUMPRODUCT 1 30", "229 SINH 1 1", "230 COSH 1 1", "231 TANH 1 1",
        "232 ASINH 1 1", "233 ACOSH 1 1", "234 ATANH 1 1", "235 DGET 3 3", "236 CREATE.OBJECT 2 11",
        "237 VOLATILE 0 1", "238 LAST.ERROR 0 0", "239 CUSTOM.UNDO 0 2", "240 CUSTOM.REPEAT 0 3",
        "241 FORMULA.CONVERT 2 5", "242 GET.LINK.INFO 2 4", "243 TEXT.BOX 1 4", "244 INFO 1 1", "245 GROUP 0 0",
        "246 GET.OBJECT 1 5", "247 DB 4 5", "248 PAUSE 0 1", "251 RESUME 0 1", "252 FREQUENCY 2 2",
        "253 ADD.TOOLBAR 0 2", "254 DELETE.TOOLBAR 1 1", "256 RESET.TOOLBAR 1 1", "257 EVALUATE 1 1",
        "258 GET.TOOLBAR 1 2", "259 GET.TOOL 1 3", "260 SPELLING.CHECK 1 3", "261 ERROR.TYPE 1 1", "262 APP.TITLE 0 1",
        "263 WINDOW.TITLE 0 1", "264 SAVE.TOOLBAR 0 2", "265 ENABLE.TOOL 3 3", "266 PRESS.TOOL 3 3",
        "267 REGISTER.ID 2 3", "268 GET.WORKBOOK 1 2", "269 AVEDEV 1 30", "270 BETADIST 3 5", "271 GAMMALN 1 1",
        "272 BETAINV 3 5", "273 BINOMDIST 4 4", "274 CHIDIST 2 2", "275 CHIINV 2 2", "276 COMBIN 2 2",
        "277 CONFIDENCE 3 3", "278 CRITBINOM 3 3", "279 EVEN 1 1", "280 EXPONDIST 3 3", "281 FDIST 3 3",
        "282 FINV 3 3", "283 FISHER 1 1", "284 FISHERINV 1 1", "285 FLOOR 2 2", "286 GAMMADIST 4 4",
        "287 GAMMAINV 3 3", "288 CEILING 2 2", "289 HYPGEOMDIST 4 4", "290 LOGNORMDIST 3 3", "291 LOGINV 3 3",
        "292 NEGBINOMDIST 3 3", "293 NORMDIST 4 4", "294 NORMSDIST 1 1", "295 NORMINV 3 3", "296 NORMSINV 1 1",
        "297 STANDARDIZE 3 3", "298 ODD 1 1", "299 PERMUT 2 2", "300 POISSON 3 3", "301 TDIST 3 3", "302 WEIBULL 4 4",
        "303 SUMXMY2 2 2", "304 SUMX2MY2 2 2", "305 SUMX2PY2 2 2", "306 CHITEST 2 2", "307 CORREL 2 2",
        "308 COVAR 2 2", "309 FORECAST 3 3", "310 FTEST 2 2", "311 INTERCEPT 2 2", "312 PEARSON 2 2", "313 RSQ 2 2",
        "314 STEYX 2 2", "315 SLOPE 2 2", "316 TTEST 4 4", "317 PROB 3 4", "318 DEVSQ 1 30", "319 GEOMEAN 1 30",
        "320 HARMEAN 1 30", "321 SUMSQ 1 30", "322 KURT 1 30", "323 SKEW 1 30", "324 ZTEST 2 3", "325 LARGE 2 2",
        "326 SMALL 2 2", "327 QUARTILE 2 2", "328 PERCENTILE 2 2", "329 PERCENTRANK 2 3", "330 MODE 1 30",
        "331 TRIMMEAN 2 2", "332 TINV 2 2", "334 MOVIE.COMMAND 3 4", "335 GET.MOVIE 2 3", "336 CONCATENATE 1 30",
        "337 POWER 2 2", "338 PIVOT.ADD.DATA 2 9", "339 GET.PIVOT.TABLE 1 2", "340 GET.PIVOT.FIELD 1 3",
        "341 GET.PIVOT.ITEM 1 4", "342 RADIANS 1 1", "343 DEGREES 1 1", "344 SUBTOTAL 2 30", "345 SUMIF 2 3",
        "346 COUNTIF 2 2", "347 COUNTBLANK 1 1", "348 SCENARIO.GET 1 2", "349 OPTIONS.LISTS.GET 1 1", "350 ISPMT 4 4",
        "351 DATEDIF 3 3", "352 DATESTRING 1 1", "353 NUMBERSTRING 2 2", "354 ROMAN 1 2", "355 OPEN.DIALOG 0 4",
        "356 SAVE.DIALOG 0 5", "357 VIEW.GET 1 2", "358 GETPIVOTDATA 2 17", "359 HYPERLINK 1 2", "360 PHONETIC 1 1",
        "361 AVERAGEA 1 30", "362 MAXA 1 30", "363 MINA 1 30", "364 STDEVPA 1 30", "365 VARPA 1 30", "366 STDEVA 1 30",
        "367 VARA 1 30", "368 BAHTTEXT 1 1", "369 THAIDAYOFWEEK 1 1", "370 THAIDIGIT 1 1", "371 THAIMONTHOFYEAR 1 1",
        "372 THAINUMSOUND 1 1", "373 THAINUMSTRING 1 1", "374 THAISTRINGLENGTH 1 1", "375 ISTHAIDIGIT 1 1",
        "376 ROUNDBAHTDOWN 1 1", "377 ROUNDBAHTUP 1 1", "378 THAIYEAR 1 1", "379 RTD 3 30",
    ];

    static readonly (string Name, int Least, int Most)[] byNumber = Build();
    static readonly Dictionary<string, int> byName = Names();

    static (string, int, int)[] Build()
    {
        var table = new (string, int, int)[0x017C];
        foreach (var entry in Entries)
        {
            var parts = entry.Split(' ');
            table[int.Parse(parts[0], System.Globalization.CultureInfo.InvariantCulture)] =
                (parts[1], int.Parse(parts[2], System.Globalization.CultureInfo.InvariantCulture), int.Parse(parts[3], System.Globalization.CultureInfo.InvariantCulture));
        }
        return table;
    }

    static Dictionary<string, int> Names()
    {
        var names = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < byNumber.Length; i++)
        {
            if (byNumber[i].Name != null)
                names.TryAdd(byNumber[i].Name, i);
        }
        return names;
    }

    /// <summary>The function of a number; null for a number the table does not have.</summary>
    public static (string Name, int Least, int Most)? Of(int number) =>
        (uint)number < (uint)byNumber.Length && byNumber[number].Name != null ? byNumber[number] : null;

    /// <summary>The number of a function by its name; -1 for a function the table does not have.</summary>
    public static int Number(string name) => byName.TryGetValue(name, out var number) ? number : -1;
}
