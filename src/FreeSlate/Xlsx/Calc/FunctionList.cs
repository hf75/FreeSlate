namespace FreeSlate.Xlsx.Calc;

// What an application shows of the worksheet functions while one is chosen or typed: the group each belongs to and
// what its arguments are, in words of our own. How many arguments a function takes is measured (Signatures.cs).
static class FunctionList
{
    /// <summary>
    /// The functions by group, each on a line with its parameters. A star says that the last parameter repeats, a number
    /// after it how many of the last ones do together. Functions after a hyphen are those Excel's own list leaves out.
    /// </summary>
    const string Text =
        """
        Financial
        ACCRINT issue, first interest, settlement, rate, par, frequency, basis, method
        ACCRINTM issue, settlement, rate, par, basis
        AMORDEGRC cost, purchase, end of first period, salvage, period, rate, basis
        AMORLINC cost, purchase, end of first period, salvage, period, rate, basis
        COUPDAYBS settlement, maturity, frequency, basis
        COUPDAYS settlement, maturity, frequency, basis
        COUPDAYSNC settlement, maturity, frequency, basis
        COUPNCD settlement, maturity, frequency, basis
        COUPNUM settlement, maturity, frequency, basis
        COUPPCD settlement, maturity, frequency, basis
        CUMIPMT rate, periods, present value, first period, last period, due
        CUMPRINC rate, periods, present value, first period, last period, due
        DB cost, salvage, life, period, months
        DDB cost, salvage, life, period, factor
        DISC settlement, maturity, price, redemption, basis
        DOLLARDE price, denominator
        DOLLARFR price, denominator
        DURATION settlement, maturity, coupon, yield, frequency, basis
        EFFECT nominal rate, periods per year
        FV rate, periods, payment, present value, due
        FVSCHEDULE principal, rates
        INTRATE settlement, maturity, investment, redemption, basis
        IPMT rate, period, periods, present value, future value, due
        IRR values, guess
        ISPMT rate, period, periods, present value
        MDURATION settlement, maturity, coupon, yield, frequency, basis
        MIRR values, finance rate, reinvestment rate
        NOMINAL effective rate, periods per year
        NPER rate, payment, present value, future value, due
        NPV rate, value*
        ODDFPRICE settlement, maturity, issue, first coupon, rate, yield, redemption, frequency, basis
        ODDFYIELD settlement, maturity, issue, first coupon, rate, price, redemption, frequency, basis
        ODDLPRICE settlement, maturity, last interest, rate, yield, redemption, frequency, basis
        ODDLYIELD settlement, maturity, last interest, rate, price, redemption, frequency, basis
        PDURATION rate, present value, future value
        PMT rate, periods, present value, future value, due
        PPMT rate, period, periods, present value, future value, due
        PRICE settlement, maturity, rate, yield, redemption, frequency, basis
        PRICEDISC settlement, maturity, discount, redemption, basis
        PRICEMAT settlement, maturity, issue, rate, yield, basis
        PV rate, periods, payment, future value, due
        RATE periods, payment, present value, future value, due, guess
        RECEIVED settlement, maturity, investment, discount, basis
        RRI periods, present value, future value
        SLN cost, salvage, life
        SYD cost, salvage, life, period
        TBILLEQ settlement, maturity, discount
        TBILLPRICE settlement, maturity, discount
        TBILLYIELD settlement, maturity, price
        VDB cost, salvage, life, start, end, factor, no switch
        XIRR values, dates, guess
        XNPV rate, values, dates
        YIELD settlement, maturity, rate, price, redemption, frequency, basis
        YIELDDISC settlement, maturity, price, redemption, basis
        YIELDMAT settlement, maturity, issue, rate, price, basis
        DateTime
        DATE year, month, day
        -DATEDIF start, end, unit
        -DATESTRING date
        DATEVALUE text
        DAY date
        DAYS end, start
        DAYS360 start, end, european
        EDATE start, months
        EOMONTH start, months
        HOUR time
        ISOWEEKNUM date
        MINUTE time
        MONTH date
        NETWORKDAYS start, end, holidays
        NETWORKDAYS.INTL start, end, weekend, holidays
        NOW
        SECOND time
        -THAIDAYOFWEEK date
        -THAIMONTHOFYEAR date
        -THAIYEAR date
        TIME hour, minute, second
        TIMEVALUE text
        TODAY
        WEEKDAY date, kind
        WEEKNUM date, kind
        WORKDAY start, days, holidays
        WORKDAY.INTL start, days, weekend, holidays
        YEAR date
        YEARFRAC start, end, basis
        Math
        ABS number
        ACOS number
        ACOSH number
        ACOT number
        ACOTH number
        AGGREGATE function, options, cells*
        ARABIC text
        ASIN number
        ASINH number
        ATAN number
        ATAN2 x, y
        ATANH number
        BASE number, radix, length
        CEILING.MATH number, step, mode
        -CEILING.PRECISE number, step
        COMBIN number, chosen
        COMBINA number, chosen
        COS angle
        COSH number
        COT angle
        COTH number
        CSC angle
        CSCH number
        DECIMAL text, radix
        DEGREES angle
        -ECMA.CEILING number, step
        EVEN number
        EXP number
        FACT number
        FACTDOUBLE number
        FLOOR.MATH number, step, mode
        -FLOOR.PRECISE number, step
        GCD number*
        INT number
        -ISO.CEILING number, step
        LCM number*
        LN number
        LOG number, base
        LOG10 number
        MDETERM matrix
        MINVERSE matrix
        MMULT matrix 1, matrix 2
        MOD number, divisor
        MROUND number, multiple
        MULTINOMIAL number*
        MUNIT size
        ODD number
        PERCENTOF part, whole
        PI
        POWER number, power
        PRODUCT number*
        QUOTIENT numerator, denominator
        RADIANS angle
        RAND
        RANDARRAY rows, columns, lowest, highest, whole numbers
        RANDBETWEEN lowest, highest
        ROMAN number, form
        ROUND number, digits
        ROUNDDOWN number, digits
        ROUNDUP number, digits
        SEC angle
        SECH number
        SEQUENCE rows, columns, start, step
        SERIESSUM x, first power, step, coefficients
        SIGN number
        SIN angle
        SINH number
        SQRT number
        SQRTPI number
        SUBTOTAL function, cells*
        SUM number*
        SUMIF cells, condition, cells to sum
        SUMIFS cells to sum, cells, condition*2
        SUMPRODUCT array*
        SUMSQ number*
        SUMX2MY2 x values, y values
        SUMX2PY2 x values, y values
        SUMXMY2 x values, y values
        TAN angle
        TANH number
        TRUNC number, digits
        Statistical
        AVEDEV number*
        AVERAGE number*
        AVERAGEA value*
        AVERAGEIF cells, condition, cells to average
        AVERAGEIFS cells to average, cells, condition*2
        BETA.DIST x, alpha, beta, cumulative, lower bound, upper bound
        BETA.INV probability, alpha, beta, lower bound, upper bound
        BINOM.DIST successes, trials, probability, cumulative
        BINOM.DIST.RANGE trials, probability, successes, most successes
        BINOM.INV trials, probability, alpha
        CHISQ.DIST x, degrees of freedom, cumulative
        CHISQ.DIST.RT x, degrees of freedom
        CHISQ.INV probability, degrees of freedom
        CHISQ.INV.RT probability, degrees of freedom
        CHISQ.TEST observed, expected
        CONFIDENCE.NORM alpha, standard deviation, sample size
        CONFIDENCE.T alpha, standard deviation, sample size
        CORREL array 1, array 2
        COUNT value*
        COUNTA value*
        COUNTBLANK cells
        COUNTIF cells, condition
        COUNTIFS cells, condition*2
        COVARIANCE.P array 1, array 2
        COVARIANCE.S array 1, array 2
        DEVSQ number*
        EXPON.DIST x, lambda, cumulative
        F.DIST x, degrees of freedom 1, degrees of freedom 2, cumulative
        F.DIST.RT x, degrees of freedom 1, degrees of freedom 2
        F.INV probability, degrees of freedom 1, degrees of freedom 2
        F.INV.RT probability, degrees of freedom 1, degrees of freedom 2
        F.TEST array 1, array 2
        FISHER x
        FISHERINV y
        FORECAST.ETS target date, values, timeline, seasonality, gaps, aggregation
        FORECAST.ETS.CONFINT target date, values, timeline, confidence, seasonality, gaps, aggregation
        FORECAST.ETS.SEASONALITY values, timeline, gaps, aggregation
        FORECAST.ETS.STAT values, timeline, statistic, seasonality, gaps, aggregation
        FORECAST.LINEAR x, y values, x values
        FREQUENCY values, bins
        GAMMA x
        GAMMA.DIST x, alpha, beta, cumulative
        GAMMA.INV probability, alpha, beta
        GAMMALN x
        GAMMALN.PRECISE x
        GAUSS x
        GEOMEAN number*
        GROWTH y values, x values, new x values, with constant
        HARMEAN number*
        HYPGEOM.DIST successes, sample size, successes in all, size of all, cumulative
        INTERCEPT y values, x values
        KURT number*
        LARGE array, place
        LINEST y values, x values, with constant, statistics
        LOGEST y values, x values, with constant, statistics
        LOGNORM.DIST x, mean, standard deviation, cumulative
        LOGNORM.INV probability, mean, standard deviation
        MAX number*
        MAXA value*
        MAXIFS cells with values, cells, condition*2
        MEDIAN number*
        MIN number*
        MINA value*
        MINIFS cells with values, cells, condition*2
        MODE.MULT number*
        MODE.SNGL number*
        NEGBINOM.DIST failures, successes, probability, cumulative
        NORM.DIST x, mean, standard deviation, cumulative
        NORM.INV probability, mean, standard deviation
        NORM.S.DIST z, cumulative
        NORM.S.INV probability
        PEARSON array 1, array 2
        PERCENTILE.EXC array, share
        PERCENTILE.INC array, share
        PERCENTRANK.EXC array, x, digits
        PERCENTRANK.INC array, x, digits
        PERMUT number, chosen
        PERMUTATIONA number, chosen
        PHI x
        POISSON.DIST x, mean, cumulative
        PROB x values, probabilities, lowest, highest
        QUARTILE.EXC array, quartile
        QUARTILE.INC array, quartile
        RANK.AVG number, cells, ascending
        RANK.EQ number, cells, ascending
        RSQ y values, x values
        SKEW number*
        SKEW.P number*
        SLOPE y values, x values
        SMALL array, place
        STANDARDIZE x, mean, standard deviation
        STDEV.P number*
        STDEV.S number*
        STDEVA value*
        STDEVPA value*
        STEYX y values, x values
        T.DIST x, degrees of freedom, cumulative
        T.DIST.2T x, degrees of freedom
        T.DIST.RT x, degrees of freedom
        T.INV probability, degrees of freedom
        T.INV.2T probability, degrees of freedom
        T.TEST array 1, array 2, tails, kind
        TREND y values, x values, new x values, with constant
        TRIMMEAN array, share
        VAR.P number*
        VAR.S number*
        VARA value*
        VARPA value*
        WEIBULL.DIST x, alpha, beta, cumulative
        Z.TEST array, x, sigma
        Lookup
        ADDRESS row, column, absolute, A1 style, sheet name
        AREAS cells
        CHOOSE index, value*
        CHOOSECOLS array, column*
        CHOOSEROWS array, row*
        COLUMN cells
        COLUMNS array
        DROP array, rows, columns
        EXPAND array, rows, columns, filler
        FIELDVALUE value, field name
        FILTER array, include, if empty
        FORMULATEXT cell
        GETPIVOTDATA data field, pivot table, field, item*2
        GROUPBY row fields, values, function, headers, totals, sort order, filter, relationship
        HLOOKUP lookup value, table, row index, approximate
        HSTACK array*
        HYPERLINK link, shown text
        IMAGE source, alternative text, sizing, height, width
        INDEX array, row, column, area
        INDIRECT text, A1 style
        LOOKUP lookup value, lookup array, result array
        MATCH lookup value, lookup array, match kind
        OFFSET cells, rows, columns, height, width
        PIVOTBY row fields, column fields, values, function, headers, row totals, row sort order, column totals, column sort order, filter, relative to
        ROW cells
        ROWS array
        RTD program, computer, topic*
        SORT array, sort index, sort order, by column
        SORTBY array, by array, sort order*2
        TAKE array, rows, columns
        TOCOL array, ignore, by column
        TOROW array, ignore, by column
        TRANSPOSE array
        TRIMRANGE cells, trim rows, trim columns
        UNIQUE array, by column, exactly once
        VLOOKUP lookup value, table, column index, approximate
        VSTACK array*
        WRAPCOLS array, count, filler
        WRAPROWS array, count, filler
        XLOOKUP lookup value, lookup array, result array, if not found, match kind, search order
        XMATCH lookup value, lookup array, match kind, search order
        Database
        DAVERAGE database, field, conditions
        DCOUNT database, field, conditions
        DCOUNTA database, field, conditions
        DGET database, field, conditions
        DMAX database, field, conditions
        DMIN database, field, conditions
        DPRODUCT database, field, conditions
        DSTDEV database, field, conditions
        DSTDEVP database, field, conditions
        DSUM database, field, conditions
        DVAR database, field, conditions
        DVARP database, field, conditions
        Text
        ARRAYTOTEXT array, form
        ASC text
        BAHTTEXT number
        CHAR number
        CLEAN text
        CODE text
        CONCAT text*
        DBCS text
        DOLLAR number, digits
        EXACT text 1, text 2
        FIND search text, text, start
        FINDB search text, text, start
        FIXED number, digits, no separators
        -ISTHAIDIGIT text
        LEFT text, count
        LEFTB text, count
        LEN text
        LENB text
        LOWER text
        MID text, start, count
        MIDB text, start, count
        -NUMBERSTRING number, kind
        NUMBERVALUE text, decimal separator, group separator
        PHONETIC cells
        PROPER text
        REGEXEXTRACT text, pattern, form, ignore case
        REGEXREPLACE text, pattern, replacement, occurrence, ignore case
        REGEXTEST text, pattern, ignore case
        REPLACE text, start, count, new text
        REPLACEB text, start, count, new text
        REPT text, count
        RIGHT text, count
        RIGHTB text, count
        -ROUNDBAHTDOWN number
        -ROUNDBAHTUP number
        SEARCH search text, text, start
        SEARCHB search text, text, start
        SUBSTITUTE text, search text, new text, occurrence
        T value
        TEXT value, format
        TEXTAFTER text, separator, occurrence, ignore case, end counts, if not found
        TEXTBEFORE text, separator, occurrence, ignore case, end counts, if not found
        TEXTJOIN separator, skip empty, text*
        TEXTSPLIT text, column separator, row separator, skip empty, ignore case, filler
        -THAIDIGIT text
        -THAINUMSOUND number
        -THAINUMSTRING number
        -THAISTRINGLENGTH text
        TRIM text
        UNICHAR number
        UNICODE text
        UPPER text
        -USDOLLAR number, digits
        VALUE text
        VALUETOTEXT value, form
        Logical
        AND condition*
        BYCOL array, function
        BYROW array, function
        FALSE
        IF condition, then, else
        IFERROR value, if error
        IFNA value, if not available
        IFS condition, result*2
        LAMBDA parameter or calculation*
        LET name, value, calculation or name*
        MAKEARRAY rows, columns, function
        MAP array, array or function*
        NOT condition
        OR condition*
        REDUCE start, array, function
        SCAN start, array, function
        SWITCH value, case, result*2
        TRUE
        XOR condition*
        Information
        CELL what, cell
        ERROR.TYPE error
        INFO what
        ISBLANK value
        ISERR value
        ISERROR value
        ISEVEN number
        ISFORMULA cells
        ISLOGICAL value
        ISNA value
        ISNONTEXT value
        ISNUMBER value
        ISODD number
        ISOMITTED parameter
        ISREF value
        ISTEXT value
        N value
        NA
        SHEET what
        SHEETS cells
        TYPE value
        Engineering
        BESSELI x, order
        BESSELJ x, order
        BESSELK x, order
        BESSELY x, order
        BIN2DEC number
        BIN2HEX number, places
        BIN2OCT number, places
        BITAND number 1, number 2
        BITLSHIFT number, shift
        BITOR number 1, number 2
        BITRSHIFT number, shift
        BITXOR number 1, number 2
        COMPLEX real part, imaginary part, suffix
        CONVERT number, from unit, to unit
        DEC2BIN number, places
        DEC2HEX number, places
        DEC2OCT number, places
        DELTA number 1, number 2
        ERF lower bound, upper bound
        ERF.PRECISE x
        ERFC x
        ERFC.PRECISE x
        GESTEP number, step
        HEX2BIN number, places
        HEX2DEC number
        HEX2OCT number, places
        IMABS complex number
        IMAGINARY complex number
        IMARGUMENT complex number
        IMCONJUGATE complex number
        IMCOS complex number
        IMCOSH complex number
        IMCOT complex number
        IMCSC complex number
        IMCSCH complex number
        IMDIV complex numerator, complex denominator
        IMEXP complex number
        IMLN complex number
        IMLOG10 complex number
        IMLOG2 complex number
        IMPOWER complex number, power
        IMPRODUCT complex number*
        IMREAL complex number
        IMSEC complex number
        IMSECH complex number
        IMSIN complex number
        IMSINH complex number
        IMSQRT complex number
        IMSUB complex number 1, complex number 2
        IMSUM complex number*
        IMTAN complex number
        OCT2BIN number, places
        OCT2DEC number
        OCT2HEX number, places
        Web
        ENCODEURL text
        FILTERXML xml, xpath
        WEBSERVICE address
        IMPORTCSV file, rows to skip, rows to take, language
        IMPORTTEXT file, delimiter or starts of columns, rows to skip, rows to take, code page, language
        Compatibility
        BETADIST x, alpha, beta, lower bound, upper bound
        BETAINV probability, alpha, beta, lower bound, upper bound
        BINOMDIST successes, trials, probability, cumulative
        CEILING number, step
        CHIDIST x, degrees of freedom
        CHIINV probability, degrees of freedom
        CHITEST observed, expected
        CONCATENATE text*
        CONFIDENCE alpha, standard deviation, sample size
        COVAR array 1, array 2
        CRITBINOM trials, probability, alpha
        EXPONDIST x, lambda, cumulative
        FDIST x, degrees of freedom 1, degrees of freedom 2
        FINV probability, degrees of freedom 1, degrees of freedom 2
        FLOOR number, step
        FORECAST x, y values, x values
        FTEST array 1, array 2
        GAMMADIST x, alpha, beta, cumulative
        GAMMAINV probability, alpha, beta
        HYPGEOMDIST successes, sample size, successes in all, size of all
        LOGINV probability, mean, standard deviation
        LOGNORMDIST x, mean, standard deviation
        MODE number*
        NEGBINOMDIST failures, successes, probability
        NORMDIST x, mean, standard deviation, cumulative
        NORMINV probability, mean, standard deviation
        NORMSDIST z
        NORMSINV probability
        PERCENTILE array, share
        PERCENTRANK array, x, digits
        POISSON x, mean, cumulative
        QUARTILE array, quartile
        RANK number, cells, ascending
        STDEV number*
        STDEVP number*
        TDIST x, degrees of freedom, tails
        TINV probability, degrees of freedom
        TTEST array 1, array 2, tails, kind
        VAR number*
        VARP number*
        WEIBULL x, alpha, beta, cumulative
        ZTEST array, x, sigma
        """;

    /// <summary>The functions in a culture's words, by its names for them.</summary>
    public static List<FunctionDescription> Of(Culture culture)
    {
        var list = new List<FunctionDescription>();
        var category = FunctionCategory.Host;
        foreach (var line in Text.Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            var hidden = line[0] == '-';
            var written = line.AsSpan(hidden ? 1 : 0);
            var blank = written.IndexOf(' ');
            var name = (blank < 0 ? written : written[..blank]).ToString();
            // The groups are written like words, the functions in capitals: Text is a group, TEXT a function.
            if (blank < 0 && name.Length > 1 && char.IsAsciiLetterLower(name[1]) && Enum.TryParse(name, out FunctionCategory next))
            {
                category = next;
                continue;
            }
            if (Functions.Find(name) is not { } function)
                continue;
            var parameters = blank < 0 ? [] : written[(blank + 1)..].ToString().Split(", ");
            var repeats = 0;
            if (parameters.Length > 0 && parameters[^1].IndexOf('*') is > 0 and var star)
            {
                repeats = parameters[^1].Length > star + 1 ? parameters[^1][star + 1] - '0' : 1;
                parameters[^1] = parameters[^1][..star];
            }
            list.Add(new FunctionDescription(culture.FunctionName(name), name, category, !hidden, function.Least, function.Most, function.Is(FunctionFlags.Volatile), function.IsAvailable,
                parameters.Select((p, i) => new FunctionParameter(culture.ParameterName(p), i >= function.Least, i >= parameters.Length - repeats)).ToArray(), culture.ListSeparator));
        }
        list.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase));
        return list;
    }
}
