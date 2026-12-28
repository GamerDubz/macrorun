"""Works out many formulas in installed Excel and keeps its answers in tests/excel/formulas.tsv,
which `cargo test` compares with this program's own on every system. Windows and pywin32 required.

A line of the file is a formula and, after a tab, what Excel gives: the rows and columns it fills and its values.
The first lines, which start with @, are the cells that the formulas look at.
"""
import itertools
import json
from pathlib import Path

from win32com.client import DispatchEx

ERRORS = {2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!", 2029: "#NAME?", 2036: "#NUM!", 2042: "#N/A", 2045: "#SPILL!", 2050: "#CALC!"}
NA = "=NA()"
CELLS = {
    "A": [3, 1, 4, 1, 5, 9, 2, 6, 5, 3],
    "B": [2.5, -1.5, 0, 10.25, 7, 3.3, 8.8, -4, 6.1, 5.5],
    "C": ["pear", "apple", "fig", "apple", None, "Kiwi", "banana", "fig", "date", "plum"],
    "D": [1, "x", True, None, 5, 7, False, 2.5, "a b  c", 10],
    "E": [45306, 45350, 45412, 45413, 45657, 45658, 45688, 45716, 45777, 46022],
    "F": [0.1, 0.2, 0.3, 0.4, 0.05, 0.15, 0.25, 0.35, 0.45, 0.5],
    "G": [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
    "H": [1, NA, 3, "=1/0", 5, "=\"\"", 7, 8, None, 10],
    "I": [-1000, 200, 250, 300, 350, 400, 150, 90, 60, 30],
}
TABLE = [["Name", "Kind", "Price", "Count"], ["pear", "fruit", 3, 10], ["leek", "veg", 2, 5], ["fig", "fruit", 7, 2], ["kale", "veg", 4, 8], ["plum", "fruit", 5, 6]]
ASKS = [["Kind", "Price", "Kind"], ["fruit", ">3", "veg"], ["veg", ">3", None]]


def corpus():
    def every(shape, *lists):
        for l in itertools.product(*lists):
            yield shape.format(*l)

    n = [0, 0.5, 1, -1, 2.5, -7.25, 100]
    for f in "ABS INT SQRT EXP LN LOG10 SIN COS TAN ASIN ACOS ATAN SINH COSH TANH DEGREES RADIANS SIGN TRUNC EVEN ODD FACT FACTDOUBLE ASINH ACOSH ATANH ACOT ACOTH COT COTH CSC CSCH SEC SECH SQRTPI GAMMA GAMMALN GAUSS PHI ERF ERFC FISHER FISHERINV ISEVEN ISODD ROUNDUP ROMAN NORM.S.INV NORMSDIST DELTA GESTEP CEILING.MATH FLOOR.MATH CEILING.PRECISE FLOOR.PRECISE ISO.CEILING N T ISNUMBER".split():
        yield from every(f + ("({},1)" if f == "ROUNDUP" else "({})"), n)
    yield from every("{}({},{})", ["ROUND", "ROUNDUP", "ROUNDDOWN", "TRUNC"], [1.285, -2.675, 1234.5678, 0.5, -0.05], [-2, 0, 1, 2, 3])
    yield from every("{}({},{})", ["MROUND", "CEILING", "FLOOR", "CEILING.MATH", "FLOOR.MATH", "CEILING.PRECISE", "FLOOR.PRECISE", "MOD", "QUOTIENT", "POWER", "ATAN2", "LOG"], [7.3, -7.3, 0, 10], [2, -2, 0.5, 0])
    yield from every("{}(-5.5,2,{})", ["CEILING.MATH", "FLOOR.MATH"], [0, 1])
    yield from every("{}({},{})", ["COMBIN", "COMBINA", "PERMUT", "PERMUTATIONA"], [10, 5, 3.9, -1], [0, 2, 3, 6])
    yield from every("{}({},{})", ["BITAND", "BITOR", "BITXOR", "BITLSHIFT", "BITRSHIFT"], [5, 255, -1], [0, 3, 7])
    yield from every("{}({})", ["DEC2BIN", "DEC2HEX", "DEC2OCT"], [0, 5, -5, 511, 600, -600])
    yield from every("{}(9,{})", ["DEC2BIN", "DEC2HEX", "DEC2OCT"], [1, 2, 6])
    yield from every('{}("{}")', ["BIN2DEC", "BIN2HEX", "BIN2OCT", "HEX2BIN", "HEX2DEC", "HEX2OCT", "OCT2BIN", "OCT2DEC", "OCT2HEX"], ["0", "101", "1111111111", "7", "FFFFFFFFFF", "zz", ""])
    yield from every('BASE({},{})', [0, 7, 255, 123456], [2, 16, 36, 37])
    yield from every('DECIMAL("{}",{})', ["ff", "zz", "101", "9"], [2, 16, 36])
    yield from every('ARABIC("{}")', ["MCMXCIX", "iv", "-X", "", "abc"])
    yield from every("ROMAN({},{})", [499, 1999, 4, 3999], [0, 1, 2, 3, 4])
    yield from ["ROMAN(4000)", "GCD(12,18,30)", "GCD(5,0)", "LCM(4,6,10)", "LCM(0,3)", "MULTINOMIAL(2,3,4)", "MULTINOMIAL(A1:A3)", "PI()", "SERIESSUM(2,0,2,A1:A4)", "SUMSQ(A1:A5)", "SUMX2MY2(A1:A5,B1:B5)", "SUMX2PY2(A1:A5,B1:B5)", "SUMXMY2(A1:A5,B1:B5)", "SUMXMY2(A1:A5,B1:B4)", "MDETERM(A1:B2)", "MDETERM(A1:C3)", "MDETERM({1,2,3;4,5,6;7,8,10})", "MINVERSE({1,2;3,4})", "MINVERSE({1,2;2,4})", "MUNIT(3)", "MMULT(A1:B2,{1,2;3,4})", "MMULT(A1:B2,A1:A3)", "2^-1^2", "-2^2", "50%%", "1=1=TRUE", "\"a\"&1+2", "\"10\"+5", "\"x\"+1", "TRUE+TRUE", "1/3*3=1", "0.1+0.2-0.3", "\"a\"<\"B\"", "\"a\"=\"A\"", "TRUE>\"z\"", "1<\"0\"", "SUM(A1:B2 B1:C3)"]
    s = ["A1:A10", "B1:B10", "D1:D10", "A1:A3", "C1:C10", "H1:H10"]
    yield from every("{}({})", "SUM AVERAGE AVERAGEA MIN MAX MINA MAXA PRODUCT COUNT COUNTA COUNTBLANK MEDIAN MODE.SNGL MODE STDEV.S STDEV.P STDEVA STDEVPA VAR.S VAR.P VARA VARPA GEOMEAN HARMEAN AVEDEV DEVSQ SKEW SKEW.P KURT SUMSQ MODE.MULT AND OR XOR CONCAT ROWS COLUMNS ROW COLUMN UNIQUE SORT TRANSPOSE TOROW TOCOL".split(), s)
    yield from every("{}(1,\"2\",TRUE)", "SUM AVERAGE AVERAGEA MIN MAX MINA MAXA COUNT COUNTA STDEVA VARPA AND OR XOR".split())
    yield from every("{}(1,\"x\",TRUE)", "SUM AVERAGE AVERAGEA MIN MAX MINA MAXA COUNT COUNTA AND OR".split())
    yield from every("{}(A1:A10,{})", ["LARGE", "SMALL"], [0, 1, 2.5, 10, 11, "{1,2,3}"])
    yield from every("{}(B1:B10,{})", ["PERCENTILE.INC", "PERCENTILE.EXC", "PERCENTILE"], [0, 0.05, 0.3, 0.5, 1, "{0.25;0.75}"])
    yield from every("{}(B1:B10,{})", ["QUARTILE.INC", "QUARTILE.EXC", "QUARTILE"], [0, 1, 2, 3, 4, 5])
    yield from every("{}(B1:B10,{})", ["PERCENTRANK.INC", "PERCENTRANK.EXC", "PERCENTRANK"], [2.5, 3, -4, 10.25, 99])
    yield from every("{}({},A1:A10,{})", ["RANK.EQ", "RANK.AVG", "RANK"], [1, 5, 9, 7], [0, 1])
    yield from ["RANK.EQ(A1:A10,A1:A10)", "TRIMMEAN(B1:B10,0.2)", "TRIMMEAN(B1:B10,0.5)", "TRIMMEAN(B1:B10,1)", "FREQUENCY(A1:A10,{2;4;6})", "FREQUENCY(A1:A10,5)", "STANDARDIZE(3,2,0.5)", "STANDARDIZE(3,2,0)"]
    yield from every("{}(A1:A10,B1:B10)", "CORREL PEARSON COVAR COVARIANCE.P COVARIANCE.S SLOPE INTERCEPT RSQ STEYX LINEST TREND F.TEST FTEST SUMPRODUCT".split())
    yield from ["LINEST(A1:A10,G1:G10,TRUE,TRUE)", "LINEST(A1:A10,G1:G10,FALSE)", "LINEST(A1:A10,F1:G10,TRUE,TRUE)", "TREND(A1:A10,G1:G10,{11;12})", "TREND(A1:A10,G1:G10,{11;12},FALSE)", "GROWTH(A1:A10,G1:G10,{11;12})", "LOGEST(A1:A10,G1:G10)", "FORECAST(11,A1:A10,G1:G10)", "FORECAST.LINEAR({11;12},A1:A10,G1:G10)", "PROB({1,2,3,4},F1:F4,2,3)", "PROB({1;2;3;4},F1:F4,2,3)", "PROB({1;2;3;4},F1:F4,2)", "T.TEST(A1:A10,B1:B10,2,1)", "T.TEST(A1:A10,B1:B10,1,2)", "T.TEST(A1:A10,B1:B10,2,3)", "CHISQ.TEST({10,20;30,40},{12,18;28,42})", "Z.TEST(A1:A10,4)", "Z.TEST(A1:A10,4,2)"]
    x, p = [0, 0.5, 1.7, 3, 12], [0, 0.01, 0.3, 0.95, 1]
    yield from every("NORM.DIST({},1,2,{})", x, ["TRUE", "FALSE"])
    yield from every("NORM.S.DIST({},{})", [-3, 0, 0.7], ["TRUE", "FALSE"])
    yield from every("{}({},{},2)", ["NORM.INV", "LOGNORM.INV", "GAMMA.INV", "CHISQ.INV", "T.INV", "T.INV.2T", "CHISQ.INV.RT", "BETA.INV", "F.INV", "F.INV.RT"], p, [3])
    yield from every("{}({},4)", ["CHISQ.INV", "T.INV", "T.INV.2T", "CHISQ.INV.RT", "TINV", "CHIINV"], p)
    yield from every("{}({},3,5)", ["F.INV", "F.INV.RT", "FINV"], p)
    yield from every("{}({},3,2,{})", ["LOGNORM.DIST", "WEIBULL.DIST", "GAMMA.DIST", "BETA.DIST", "F.DIST"], [0.2, 0.5, 1.7, 0], ["TRUE", "FALSE"])
    yield from every("BETA.DIST({},2,3,TRUE,1,4)", [1, 2, 3.5, 5])
    yield from every("{}({},4,{})", ["CHISQ.DIST", "T.DIST"], [0.5, 2, 10], ["TRUE", "FALSE"])
    yield from every("{}({},4)", ["CHISQ.DIST.RT", "T.DIST.2T", "T.DIST.RT", "CHIDIST"], [0.5, 2, 10])
    yield from ["TDIST(2,4,1)", "TDIST(2,4,2)", "FDIST(2,3,5)", "F.DIST.RT(2,3,5)", "T.DIST(-1.5,7,TRUE)"]
    yield from every("{}({},0.7,{})", ["EXPON.DIST", "POISSON.DIST"], [0, 1, 3], ["TRUE", "FALSE"])
    yield from every("BINOM.DIST({},10,0.3,{})", [0, 3, 10, 11], ["TRUE", "FALSE"])
    yield from every("NEGBINOM.DIST({},3,0.4,{})", [0, 2, 6], ["TRUE", "FALSE"])
    yield from every("HYPGEOM.DIST({},5,8,20,{})", [0, 2, 5], ["TRUE", "FALSE"])
    yield from ["BINOM.INV(10,0.3,0.8)", "CRITBINOM(10,0.3,0.2)", "BINOM.DIST.RANGE(10,0.3,2)", "BINOM.DIST.RANGE(10,0.3,2,4)", "CONFIDENCE.NORM(0.05,2,30)", "CONFIDENCE.T(0.05,2,30)", "CONFIDENCE(0.1,1,10)"]
    yield from ["PMT(0.05/12,60,-20000)", "PMT(0,10,1000)", "PV(0.04,10,-100,0,1)", "FV(0.04,10,-100,-1000)", "NPER(0.01,-100,1000)", "RATE(48,-200,8000)", "IPMT(0.01,3,36,8000)", "PPMT(0.01,3,36,8000)", "IPMT(0.01,3,36,8000,0,1)", "PPMT(0.01,1,36,8000,0,1)", "NPV(0.1,I1:I6)", "IRR(I1:I6)", "IRR(I1:I3)", "XNPV(0.09,I1:I5,E1:E5)", "XIRR(I1:I6,E1:E6)", "MIRR(I1:I6,0.1,0.12)", "SLN(30000,7500,10)", "SYD(30000,7500,10,3)", "FVSCHEDULE(1000,{0.09,0.11,0.1})", "FVSCHEDULE(1000,F1:F3)", "RRI(96,10000,11000)", "PDURATION(0.025,2000,2200)", "ISPMT(0.1,1,3,8000)", "EFFECT(0.0525,4)", "NOMINAL(0.0543,4)", "CUMIPMT(0.0075,360,125000,13,24,0)", "CUMPRINC(0.0075,360,125000,13,24,0)", "CUMIPMT(0.0075,360,125000,1,1,1)", "CUMPRINC(0.0075,360,125000,1,3,1)", "DOLLARDE(1.02,16)", "DOLLARFR(1.125,16)", "DOLLARDE(-1.1,32)", "VDB(2400,300,10,0,1)", "VDB(2400,300,10,2,5)", "VDB(2400,300,10,0,0.875,1.5)", "VDB(2400,300,10,6,10)", "VDB(2400,300,10,6,10,2,TRUE)"]
    yield from every("DB(1000000,100000,6,{},7)", [1, 2, 6, 7])
    yield from every("DDB(2400,300,10,{})", [1, 5, 10])
    yield from ["DDB(2400,300,10,2,1.5)", "DB(1000,100,5,3)"]
    d = ["E1", "E2", "E5", "E10"]
    yield from every("{}({})", "YEAR MONTH DAY WEEKDAY WEEKNUM ISOWEEKNUM".split(), d)
    yield from every("WEEKDAY(E3,{})", [1, 2, 3, 11, 14, 17, 4])
    yield from every("WEEKNUM(E6,{})", [1, 2, 11, 15, 21, 3])
    yield from every("{}(E2,{})", ["EDATE", "EOMONTH", "WORKDAY"], [-13, 0, 1, 12])
    yield from every("DATEDIF(E2,E9,\"{}\")", ["d", "m", "y", "ym", "md", "yd", "q"])
    yield from every("{}(E2,E5,{})", ["YEARFRAC"], [0, 1, 2, 3, 4])
    yield from every("DAYS360({},{},{})", ["E2", "E7"], ["E8", "E10"], ["FALSE", "TRUE"])
    yield from ["NETWORKDAYS(E1,E5)", "NETWORKDAYS(E5,E1)", "NETWORKDAYS(E1,E5,E2:E4)", "NETWORKDAYS.INTL(E1,E5,11)", "NETWORKDAYS.INTL(E1,E5,\"0000111\",E2:E4)", "NETWORKDAYS.INTL(E1,E5,2)", "WORKDAY.INTL(E1,30,7)", "WORKDAY.INTL(E1,-30,\"1000001\")", "WORKDAY(E1,20,E2:E4)", "NETWORKDAYS.INTL(E1,E5,\"1111111\")", "WORKDAY.INTL(E1,5,\"1111111\")", "DATE(2024,14,-3)", "DATE(99,1,1)", "TIME(25,61,61)", "HOUR(0.75)", "MINUTE(0.7512)", "SECOND(0.75123)", "DATEVALUE(\"2024-02-29\")", "TIMEVALUE(\"13:45\")", "DAYS(E5,E1)", "EDATE(E1:E3,1)", "YEAR(E1:E10)"]
    yield from ["LEFT(C1,2)", "LEFT(C1:C4,1)", "RIGHT(\"abc\",5)", "MID(\"abcdef\",2,3)", "MID(\"abc\",5,1)", "LEN(D9)", "TRIM(D9)", "UPPER(C1:C3)", "PROPER(\"it's a o'neil-smith 2nd\")", "FIND(\"p\",C2)", "FIND(\"P\",C2)", "SEARCH(\"P?L\",C2)", "SEARCH(\"~*\",\"a*b\")", "SUBSTITUTE(\"banana\",\"a\",\"o\",2)", "SUBSTITUTE(\"banana\",\"an\",\"\")", "REPLACE(\"abcdef\",2,3,\"X\")", "REPT(\"ab\",3)", "EXACT(\"a\",\"A\")", "CHAR(65)", "CODE(\"a\")", "UNICHAR(8364)", "UNICODE(\"€\")", "TEXTJOIN(\", \",TRUE,C1:C10)", "TEXTJOIN(\",\",FALSE,C1:C10)", "TEXTJOIN({\",\",\";\"},TRUE,A1:A5)", "CONCAT(A1:B3)", "VALUE(\"$1,234.50\")", "VALUE(\"12%\")", "NUMBERVALUE(\"1.234,5\",\",\",\".\")", "FIXED(1234.567,1)", "FIXED(1234.567,-2,TRUE)", "TEXT(1234.567,\"#,##0.00\")", "TEXT(E1,\"yyyy-mm-dd ddd\")", "TEXT(0.256,\"0.0%\")", "TEXT(-5,\"0;(0)\")", "TEXT(1.5,\"# ?/?\")", "TEXT(E1:E2,\"mmm\")", "TEXTBEFORE(\"a-b-c\",\"-\")", "TEXTBEFORE(\"a-b-c\",\"-\",2)", "TEXTBEFORE(\"a-b-c\",\"-\",-1)", "TEXTBEFORE(\"abc\",\"-\")", "TEXTBEFORE(\"abc\",\"-\",1,0,1)", "TEXTBEFORE(\"abc\",\"-\",1,0,0,\"none\")", "TEXTBEFORE(\"aXbxc\",\"x\",1,1)", "TEXTAFTER(\"a-b-c\",\"-\")", "TEXTAFTER(\"a-b-c\",\"-\",2)", "TEXTAFTER(\"a-b-c\",\"-\",-1)", "TEXTAFTER(\"a-b;c\",{\";\",\"-\"},2)", "TEXTAFTER(\"abc\",\"-\",1,0,1)", "TEXTAFTER(\"abc\",\"\")", "TEXTBEFORE(\"abc\",\"\")", "TEXTAFTER(C1:C3,\"p\")", "TEXTSPLIT(\"a,b;c\",\",\",\";\")", "TEXTSPLIT(\"a,,b\",\",\")", "TEXTSPLIT(\"a,,b\",\",\",,TRUE)", "TEXTSPLIT(\"a b,c\",{\" \",\",\"})", "TEXTSPLIT(\"1x2X3\",\"x\",,,1)", "TEXTSPLIT(\"a,b;c\",\",\",\";\",,,\"-\")", "VALUETOTEXT(\"a\",1)", "VALUETOTEXT(12.5)", "ARRAYTOTEXT(A1:B2)", "ARRAYTOTEXT(C1:D3,1)", "CLEAN(\"a\"&CHAR(7)&\"b\")", "REGEXTEST(\"abc12\",\"[0-9]+\")", "REGEXEXTRACT(\"ab12cd34\",\"[0-9]+\",1)", "REGEXEXTRACT(\"ab12cd34\",\"([a-z]+)([0-9]+)\",2)", "REGEXEXTRACT(\"abc\",\"[0-9]\")", "REGEXREPLACE(\"ab12cd34\",\"[0-9]+\",\"#\")", "REGEXREPLACE(\"ab12cd34\",\"[0-9]+\",\"#\",2)", "REGEXREPLACE(\"ab12\",\"([a-z]+)([0-9]+)\",\"$2$1\")", "REGEXTEST(\"ABC\",\"b\",1)", "ENCODEURL(\"a b&c/é\")", "LENB(\"abc\")", "ISTEXT(C1:C6)", "T(C1)", "DOLLAR(1234.567)"]
    yield from ["IF(A1:A4>2,A1:A4,\"\")", "IF({TRUE,FALSE},1,2)", "IFS(A1>5,\"big\",A1>2,\"mid\",TRUE,\"small\")", "IFS(A1:A4>3,\"big\",A1:A4>1,\"mid\",TRUE,\"small\")", "IFS(FALSE,1)", "SWITCH(A1,1,\"one\",3,\"three\",\"other\")", "SWITCH(A1:A4,1,\"one\",3,\"three\",\"other\")", "SWITCH(9,1,2)", "CHOOSE(2,\"a\",\"b\")", "CHOOSE({1,2},A1:A3,C1:C3)", "CHOOSE({2,1},\"a\",\"b\")", "CHOOSE(3,1,2)", "IFERROR(H1:H5,0)", "IFNA(H1:H5,\"none\")", "IFERROR(1/0,\"e\")", "ISERROR(H1:H5)", "ISNA(H1:H5)", "ISERR(H1:H5)", "ERROR.TYPE(H4)", "ISBLANK(D1:D5)", "ISNUMBER(D1:D5)", "ISLOGICAL(D1:D5)", "ISNONTEXT(D1:D5)", "TYPE(D3)", "TYPE(\"a\")", "TYPE({1,2})", "NOT(D3)", "AND(A1:A3>0,TRUE)", "N(D3)", "ISFORMULA(H2)", "ISFORMULA(H1:H4)", "FORMULATEXT(H4)", "FORMULATEXT(A1)", "SHEET()", "SHEETS()", "ISREF(A1)", "ISREF(1)", "AREAS((A1,B1:B2))", "NA()", "CELL(\"address\",B3)", "CELL(\"row\",B3)", "CELL(\"col\",B3)", "CELL(\"contents\",B2)", "CELL(\"type\",C1)", "ADDRESS(3,4)", "ADDRESS(3,4,4,FALSE)", "ADDRESS(3,4,2,TRUE,\"My Sheet\")"]
    yield from ["VLOOKUP(\"fig\",K1:N6,3,FALSE)", "VLOOKUP(\"F*\",K1:N6,4,FALSE)", "VLOOKUP({\"fig\";\"kale\"},K1:N6,4,FALSE)", "VLOOKUP(\"fig\",K1:N6,{3,4},FALSE)", "VLOOKUP(\"zz\",K1:N6,2,FALSE)", "VLOOKUP(\"fig\",K1:N6,5,FALSE)", "VLOOKUP(4.5,G1:I10,3)", "HLOOKUP(\"Price\",K1:N6,3,FALSE)", "HLOOKUP(\"zz\",K1:N6,3,FALSE)", "MATCH(4,A1:A10,0)", "MATCH(5.5,G1:G10)", "MATCH(5.5,{9,7,5,3},-1)", "MATCH({1,9,8},A1:A10,0)", "MATCH(\"*n*\",C1:C10,0)", "XMATCH(5.5,G1:G10,1)", "XMATCH(5.5,G1:G10,-1)", "XMATCH(1,A1:A10,0,-1)", "XMATCH(\"f*\",C1:C10,2)", "XLOOKUP(\"fig\",K2:K6,M2:M6)", "XLOOKUP(\"fig\",K2:K6,L2:N6)", "XLOOKUP({\"fig\";\"leek\"},K2:K6,M2:M6)", "XLOOKUP(\"zz\",K2:K6,M2:M6)", "XLOOKUP(\"zz\",K2:K6,M2:M6,\"none\")", "XLOOKUP({\"fig\";\"zz\"},K2:K6,M2:M6,\"none\")", "XLOOKUP(4.5,M2:M6,K2:K6,,-1)", "XLOOKUP(4.5,M2:M6,K2:K6,,1)", "XLOOKUP(\"fruit\",L2:L6,K2:K6,,0,-1)", "XLOOKUP(\"Price\",K1:N1,K2:N6)", "XLOOKUP(\"leek\",K2:K6,XLOOKUP(\"Price\",K1:N1,K2:N6))", "SUM(XLOOKUP(\"pear\",K2:K6,M2:M6):XLOOKUP(\"fig\",K2:K6,M2:M6))", "LOOKUP(5.5,G1:G10,C1:C10)", "LOOKUP(2,1/(A1:A10=1),G1:G10)", "LOOKUP(0,G1:G10)", "INDEX(K1:N6,3,2)", "INDEX(K1:N6,0,2)", "INDEX(K1:N6,3,0)", "INDEX(K1:N6,9,1)", "INDEX(A1:A10,{1;3;5})", "INDEX(K1:N6,{1;3},{1,3})", "INDEX(A1:A10,3)", "SUM(INDEX(A1:B10,0,1))", "OFFSET(A1,2,1)", "OFFSET(A1,1,0,3,2)", "SUM(OFFSET(A1,0,0,3,2))", "OFFSET(A1,-1,0)", "INDIRECT(\"B2\")", "INDIRECT(\"A1:A3\")", "INDIRECT(\"R2C1\",FALSE)", "INDIRECT(\"zz\")", "TRANSPOSE(K1:N2)", "ROW(A2:A4)", "COLUMN(A1:C1)", "ROW()", "ROWS(K1:N6)", "HYPERLINK(\"http://x\",\"go\")"]
    yield from ["SUMIF(L2:L6,\"fruit\",M2:M6)", "SUMIF(A1:A10,\">3\")", "SUMIF(L2:L6,{\"fruit\";\"veg\"},M2:M6)", "SUMIF(C1:C10,\"*p*\",A1:A10)", "SUMIF(C1:C10,\"\",A1:A10)", "SUMIF(C1:C10,\"<>fig\",A1:A10)", "COUNTIF(C1:C10,\"f?g\")", "COUNTIF(C1:C10,\"<>\")", "COUNTIF(D1:D10,7)", "COUNTIF(D1:D10,\"7\")", "COUNTIF(D1:D10,TRUE)", "COUNTIF(H1:H10,\"#N/A\")", "COUNTIF(C1:C10,\">fig\")", "COUNTIF(C1:C4,C1:C4)", "AVERAGEIF(L2:L6,\"veg\",M2:M6)", "AVERAGEIF(L2:L6,\"zz\",M2:M6)", "SUMIFS(M2:M6,L2:L6,\"fruit\",N2:N6,\">5\")", "SUMIFS(M2:M6,L2:L6,{\"fruit\",\"veg\"},N2:N6,\">5\")", "SUMIFS(M2:M6,L2:L6,{\"fruit\",\"veg\"},N2:N6,{\">5\";\">1\"})", "COUNTIFS(L2:L6,\"fruit\",M2:M6,\">=5\")", "AVERAGEIFS(M2:M6,L2:L6,\"fruit\")", "MAXIFS(M2:M6,L2:L6,\"veg\")", "MINIFS(M2:M6,L2:L6,\"zz\")"]
    yield from every("{}(K1:N6,\"{}\",P1:Q3)", "DSUM DAVERAGE DCOUNT DCOUNTA DMAX DMIN DPRODUCT DSTDEV DSTDEVP DVAR DVARP DGET".split(), ["Price"])
    yield from ["DSUM(K1:N6,4,P1:P2)", "DCOUNT(K1:N6,,P1:P2)", "DGET(K1:N6,\"Name\",P1:Q2)", "DSUM(K1:N6,\"zz\",P1:P2)", "DSUM(K1:N6,\"Price\",Q1:R2)"]
    yield from ["SUBTOTAL(9,A1:A10)", "SUBTOTAL(1,B1:B10)", "SUBTOTAL(103,C1:C10)", "AGGREGATE(9,6,H1:H10)", "AGGREGATE(14,6,H1:H10,2)", "AGGREGATE(4,4,A1:A10)", "AGGREGATE(16,6,A1:A10,0.5)", "AGGREGATE(15,6,A1:A10/(C1:C10=\"fig\"),1)", "AGGREGATE(12,4,A1:A10)", "SUMPRODUCT((A1:A10>2)*(B1:B10))", "SUMPRODUCT(--(C1:C10=\"fig\"),A1:A10)", "SUMPRODUCT(A1:A3,B1:B4)", "SUM((A1:A10>2)*B1:B10)", "MAX(IF(C1:C10=\"fig\",A1:A10))"]
    yield from ["SORT(A1:A10,1,-1)", "SORT(K2:N6,3)", "SORT(K2:N6,{2,3},{1,-1})", "SORT(K1:N2,1,1,TRUE)", "SORT(K2:N6,9)", "SORTBY(K2:K6,M2:M6)", "SORTBY(K2:N6,L2:L6,1,M2:M6,-1)", "SORTBY(A1:A3,B1:B4)", "UNIQUE(K2:L6)", "UNIQUE(L2:L6)", "UNIQUE(L2:L6,,TRUE)", "UNIQUE(C1:C10,FALSE,TRUE)", "UNIQUE({1,2,1},TRUE)", "FILTER(K2:N6,L2:L6=\"fruit\")", "FILTER(K2:N6,L2:L6=\"zz\")", "FILTER(K2:N6,L2:L6=\"zz\",\"none\")", "FILTER(K2:N6,(L2:L6=\"fruit\")*(M2:M6>3))", "FILTER(K1:N6,K1:N1=\"Price\")", "FILTER(A1:A10,A1:A9>2)", "FILTER(A1:A10,ISNUMBER(D1:D10))", "SEQUENCE(3)", "SEQUENCE(2,3,10,-2)", "SEQUENCE(0)", "TAKE(K1:N6,2)", "TAKE(K1:N6,-2,2)", "TAKE(K1:N6,,-1)", "TAKE(A1:A3,9)", "TAKE(A1:A3,0)", "DROP(K1:N6,4)", "DROP(K1:N6,-4,1)", "DROP(A1:A3,3)", "CHOOSEROWS(K1:N6,1,-1)", "CHOOSEROWS(A1:A3,4)", "CHOOSECOLS(K1:N3,{3,1})", "VSTACK(A1:A2,B1:C2)", "VSTACK(A1:A2,\"end\")", "HSTACK(A1:A2,B1:B3)", "HSTACK(\"a\",1,TRUE)", "TOROW(A1:B3)", "TOROW(A1:B3,0,TRUE)", "TOCOL(C1:D5,1)", "TOCOL(H1:H10,3)", "TOCOL(A1:B3,,TRUE)", "WRAPROWS(A1:A7,3)", "WRAPROWS(A1:A7,3,\"-\")", "WRAPCOLS(A1:A7,3)", "WRAPCOLS(A1:B3,2)", "EXPAND(A1:B2,3,3)", "EXPAND(A1:B2,3,3,0)", "EXPAND(A1:B2,1)", "TRIMRANGE(A1:A20)", "SUM(SEQUENCE(10))", "A1:A3*{1,2}", "A1:A3+B1:B2", "{1,2;3,4}*2", "A1:A3&\"x\"", "-A1:A3", "A1:A3%", "PERCENTOF(A1:A3,A1:A10)", "ROWS(SEQUENCE(4,2))", "INDEX(SORT(A1:A10),SEQUENCE(3))"]
    yield from ["LET(x,2,y,x*3,x+y)", "LET(x,1/0,IFERROR(x,0))", "LET(r,A1:A5,SUM(r)/COUNT(r))", "LAMBDA(x,y,x*y)(3,4)", "LAMBDA(x,x+1)", "LAMBDA(x,x)(1,2)", "LET(f,LAMBDA(a,a^2),f(5)+f(2))", "LET(k,10,f,LAMBDA(a,a+k),MAP(A1:A3,f))", "MAP(A1:A4,LAMBDA(v,IF(v>2,v,0)))", "MAP(A1:A3,B1:B3,LAMBDA(a,b,a*b))", "MAP(A1:B2,LAMBDA(v,v*2))", "REDUCE(0,A1:A5,LAMBDA(a,v,a+v))", "REDUCE(,A1:A5,LAMBDA(a,v,a*v))", "REDUCE(1,A1:A5,LAMBDA(a,v,a*v))", "SCAN(0,A1:A5,LAMBDA(a,v,a+v))", "SCAN(\"\",C1:C3,LAMBDA(a,v,a&LEFT(v)))", "BYROW(A1:B4,LAMBDA(r,SUM(r)))", "BYCOL(A1:B4,LAMBDA(c,MAX(c)))", "BYROW(A1:B4,SUM)", "MAKEARRAY(2,3,LAMBDA(r,c,r*10+c))", "LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(5)", "LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(5,1)", "LET(f,LAMBDA(me,n,IF(n<2,1,n*me(me,n-1))),f(f,5))", "REDUCE(\"\",A1:A3,LAMBDA(a,v,VSTACK(a,v)))", "SUM(MAP(A1:A3,LAMBDA(v,SUM(B1:B3)*v)))", "MAP(A1:A2,LAMBDA(v,SEQUENCE(2)))", "COUNTIF(A1:A10,\">\"&AVERAGE(A1:A10))"]
    yield from every('CONVERT(2.5,"{}")', ['mi","km', 'kg","lbm', 'C","F', 'F","K', 'l","gal', 'hr","mn', 'm","kg', 'in","cm', 'ft","m', 'J","cal', 'HP","W', 'atm","Pa', 'km2","ha', 'kbyte","bit', 'yr","day', 'mph","m/s', 'oz","g', 'ft^2","m^2'])


def shown(value):
    if isinstance(value, bool) or value is None:
        return value
    if isinstance(value, int) and value < -2146820000:
        return {"e": ERRORS.get(value + 2146828288, str(value))}
    return value


def main():
    formulas = list(dict.fromkeys(corpus()))
    excel = DispatchEx("Excel.Application")
    out = []
    try:
        excel.Visible = False
        excel.DisplayAlerts = False
        assert excel.DecimalSeparator == ".", "set the decimal separator of Windows to a point first"
        book = excel.Workbooks.Add()
        sheet = book.Worksheets(1)
        while book.Worksheets.Count > 1:
            book.Worksheets(2).Delete()

        def put(name, value):
            if value is None:
                return
            sheet.Range(name).Value2 = value
            out.append(f"@{name}\t{json.dumps(value, ensure_ascii=False)}")

        for column, values in CELLS.items():
            for row, value in enumerate(values, 1):
                put(f"{column}{row}", value)
        for columns, block in (("KLMN", TABLE), ("PQR", ASKS)):
            for row, values in enumerate(block, 1):
                for column, value in zip(columns, values):
                    put(f"{column}{row}", value)
        at = sheet.Range("T1")
        refused = []
        for formula in formulas:
            try:
                at.Formula2 = "=" + formula
            except Exception:  # Excel does not take it as a formula
                refused.append(formula)
                continue
            area = at.SpillingToRange if at.HasSpill else at
            values = area.Value2
            grid = values if isinstance(values, tuple) else ((values,),)
            out.append(f"{formula}\t{json.dumps([[shown(v) for v in row] for row in grid], ensure_ascii=False, separators=(',', ':'))}")
            at.ClearContents()
        book.Close(False)
        print(f"Excel {excel.Version} build {excel.Build}: {len(out)} lines; not formulas there: {refused}")
    finally:
        excel.Quit()
    Path("tests/excel/formulas.tsv").write_text("\n".join(out) + "\n", encoding="utf-8", newline="\n")


if __name__ == "__main__":
    main()
