/**
 * Every worksheet function in Microsoft Excel (Excel for Microsoft 365), for the
 * coverage audit in scripts/function-audit.mjs.
 *
 * Source: Microsoft Support, "Excel functions (alphabetical)", read on 2026-12-07
 * through an automated page reader (the page was not parsed by this repo's own code,
 * so a transcription slip is possible; two independent reads agreed on the entries
 * spot-checked). Names and categories are the page's, with these corrections:
 *  - combined rows such as "FIND, FINDB" are split into one entry per function;
 *  - NORMINV / NORM.INV, whose categories the page prints swapped, are Compatibility /
 *    Statistical like every other pair, and "Look and reference" is "Lookup and reference";
 *  - STOCKHISTORY is filed under Financial.
 * `since` is the page's version badge where it shows one. Where it shows none the
 * value is from general knowledge and is NOT verified against Microsoft:
 * `2007` for the functions added in Excel 2007, `2010` for a few the page leaves
 * unbadged (AGGREGATE, CEILING.PRECISE, FLOOR.PRECISE, HYPGEOM.DIST), otherwise `pre-2007`.
 *
 * The page also lists "dot functions" (methods on entity values, e.g. `.GetFields()`).
 * They are kept here under their own category so the count matches the page.
 *
 * SUPPLEMENT lists functions that exist in Excel but are not on that page; these are
 * from general knowledge, unverified, and reported separately by the audit.
 */

export type ExcelCategory =
  | 'Math and trigonometry'
  | 'Financial'
  | 'Lookup and reference'
  | 'Logical'
  | 'Text'
  | 'Statistical'
  | 'Compatibility'
  | 'Engineering'
  | 'Information'
  | 'Date and time'
  | 'Database'
  | 'Cube'
  | 'Web'
  | 'Add-in and Automation'
  | 'Dot function'

export type ExcelVersion = 'pre-2007' | '2007' | '2010' | '2013' | '2016' | '2019' | '2021' | '2024' | '365'

export interface ExcelFunction {
  name: string
  category: ExcelCategory
  /** First Excel version that has the function. */
  since: ExcelVersion
  /** False for SUPPLEMENT entries, which are not on Microsoft's alphabetical page. */
  listed: boolean
}

const CATEGORY: Record<string, ExcelCategory> = {
  M: 'Math and trigonometry',
  F: 'Financial',
  L: 'Lookup and reference',
  G: 'Logical',
  T: 'Text',
  S: 'Statistical',
  C: 'Compatibility',
  E: 'Engineering',
  I: 'Information',
  D: 'Date and time',
  B: 'Database',
  U: 'Cube',
  W: 'Web',
  A: 'Add-in and Automation',
  X: 'Dot function',
}

// One entry per function: NAME:category[:since]. No version means `pre-2007`.
const LISTED = `
ABS:M ACCRINT:F ACCRINTM:F ACOS:M ACOSH:M ACOT:M:2013 ACOTH:M:2013 AGGREGATE:M:2010 ADDRESS:L AMORDEGRC:F AMORLINC:F AND:G
ARABIC:M:2013 AREAS:L ARRAYTOTEXT:T:2021 ASC:T ASIN:M ASINH:M ATAN:M ATAN2:M ATANH:M AVEDEV:S AVERAGE:S AVERAGEA:S
AVERAGEIF:S:2007 AVERAGEIFS:S:2007
BAHTTEXT:T BASE:M:2013 BESSELI:E BESSELJ:E BESSELK:E BESSELY:E BETADIST:C BETA.DIST:S:2010 BETAINV:C BETA.INV:S:2010
BIN2DEC:E BIN2HEX:E BIN2OCT:E BINOMDIST:C BINOM.DIST:S:2010 BINOM.DIST.RANGE:S:2013 BINOM.INV:S:2010 BITAND:E:2013
BITLSHIFT:E:2013 BITOR:E:2013 BITRSHIFT:E:2013 BITXOR:E:2013 BYCOL:G:2024 BYROW:G:2024
CALL:A CEILING:C CEILING.MATH:M:2013 CEILING.PRECISE:M:2010 CELL:I CHAR:T CHIDIST:C CHIINV:C CHITEST:C CHISQ.DIST:S:2010
CHISQ.DIST.RT:S:2010 CHISQ.INV:S:2010 CHISQ.INV.RT:S:2010 CHISQ.TEST:S:2010 CHOOSE:L CHOOSECOLS:L:2024 CHOOSEROWS:L:2024
CLEAN:T CODE:T COLUMN:L COLUMNS:L COMBIN:M COMBINA:M:2013 COMPLEX:E CONCAT:T:2019 CONCATENATE:T CONFIDENCE:C
CONFIDENCE.NORM:S:2010 CONFIDENCE.T:S:2010 CONVERT:E CORREL:S COS:M COSH:M COT:M:2013 COTH:M:2013 COUNT:S COUNTA:S
COUNTBLANK:S COUNTIF:S COUNTIFS:S:2007 COUPDAYBS:F COUPDAYS:F COUPDAYSNC:F COUPNCD:F COUPNUM:F COUPPCD:F COVAR:C
COVARIANCE.P:S:2010 COVARIANCE.S:S:2010 CRITBINOM:C CSC:M:2013 CSCH:M:2013 CUBEKPIMEMBER:U:2007 CUBEMEMBER:U:2007
CUBEMEMBERPROPERTY:U:2007 CUBERANKEDMEMBER:U:2007 CUBESET:U:2007 CUBESETCOUNT:U:2007 CUBEVALUE:U:2007 CUMIPMT:F CUMPRINC:F
DATE:D DATEDIF:D DATEVALUE:D DAVERAGE:B DAY:D DAYS:D:2013 DAYS360:D DB:F DBCS:T:2013 DCOUNT:B DCOUNTA:B DDB:F DEC2BIN:E
DEC2HEX:E DEC2OCT:E DECIMAL:M:2013 DEGREES:M DELTA:E DETECTLANGUAGE:T:365 DEVSQ:S DGET:B DISC:F DMAX:B DMIN:B DOLLAR:T
DOLLARDE:F DOLLARFR:F DPRODUCT:B DROP:L:2024 DSTDEV:B DSTDEVP:B DSUM:B DURATION:F DVAR:B DVARP:B
EDATE:D EFFECT:F ENCODEURL:W:2013 ENTITY:L:365 EOMONTH:D ERF:E ERF.PRECISE:E:2010 ERFC:E ERFC.PRECISE:E:2010 ERROR.TYPE:I
EUROCONVERT:A EVEN:M EXACT:T EXP:M EXPAND:L:2024 EXPON.DIST:S:2010 EXPONDIST:C
FACT:M FACTDOUBLE:M FALSE:G F.DIST:S:2010 FDIST:C F.DIST.RT:S:2010 FIELDVALUE:L:365 FILTER:L:2021 FILTERXML:W:2013 FIND:T
FINDB:T F.INV:S:2010 F.INV.RT:S:2010 FINV:C FISHER:S FISHERINV:S FIXED:T FLOOR:C FLOOR.MATH:M:2013 FLOOR.PRECISE:M:2010
FORECAST:S FORECAST.ETS:S:2016 FORECAST.ETS.CONFINT:S:2016 FORECAST.ETS.SEASONALITY:S:2016 FORECAST.ETS.STAT:S:2016
FORECAST.LINEAR:S:2016 FORMATNUMBER:T:365 FORMULATEXT:L:2013 FREQUENCY:S F.TEST:S:2010 FTEST:C FV:F FVSCHEDULE:F
GAMMA:S:2013 GAMMA.DIST:S:2010 GAMMADIST:C GAMMA.INV:S:2010 GAMMAINV:C GAMMALN:S GAMMALN.PRECISE:S:2010 GAUSS:S:2013 GCD:M
GEOMEAN:S GESTEP:E .GetFieldNames:X:365 .GetFields:X:365 .GetFieldValues:X:365 GETPIVOTDATA:L GROUPBY:L:365 GROWTH:S
HARMEAN:S .HasField:X:365 HEX2BIN:E HEX2DEC:E HEX2OCT:E HLOOKUP:L HOUR:D HSTACK:L:2024 HYPERLINK:L HYPGEOM.DIST:S:2010
HYPGEOMDIST:C
IF:G IFERROR:G:2007 IFNA:G:2013 IFS:G:2019 IMABS:E IMAGE:L:2024 IMAGINARY:E IMARGUMENT:E IMCONJUGATE:E IMCOS:E
IMCOSH:E:2013 IMCOT:E:2013 IMCSC:E:2013 IMCSCH:E:2013 IMDIV:E IMEXP:E IMLN:E IMLOG10:E IMLOG2:E IMPOWER:E IMPRODUCT:E
IMREAL:E IMSEC:E:2013 IMSECH:E:2013 IMSIN:E IMSINH:E:2013 IMSQRT:E IMSUB:E IMSUM:E IMTAN:E:2013 INDEX:L INDIRECT:L INFO:I
INT:M INTERCEPT:S INTRATE:F IPMT:F IRR:F ISBLANK:I ISERR:I ISERROR:I ISEVEN:I ISFORMULA:I:2013 ISLOGICAL:I ISNA:I
ISNONTEXT:I ISNUMBER:I ISODD:I ISOMITTED:I:2024 ISREF:I ISTEXT:I ISO.CEILING:M:2013 ISOWEEKNUM:D:2013 ISPMT:F
JIS:T
KURT:S
LAMBDA:G:2024 LARGE:S LCM:M LEFT:T LEFTB:T LEN:T LENB:T LET:G:2021 LINEST:S LN:M LOG:M LOG10:M LOGEST:S LOGINV:C
LOGNORM.DIST:S:2010 LOGNORMDIST:C LOGNORM.INV:S:2010 LOOKUP:L LOWER:T
MAKEARRAY:G:2024 MAP:G:2024 MATCH:L MAX:S MAXA:S MAXIFS:S:2019 MDETERM:M MDURATION:F MEDIAN:S MID:T MIDB:T MIN:S
MINIFS:S:2019 MINA:S MINUTE:D MINVERSE:M MIRR:F MMULT:M MOD:M MODE:C MODE.MULT:S:2010 MODE.SNGL:S:2010 MONTH:D MROUND:M
MULTINOMIAL:M MUNIT:M:2013
N:I NA:I NEGBINOM.DIST:S:2010 NEGBINOMDIST:C NETWORKDAYS:D NETWORKDAYS.INTL:D:2010 NOMINAL:F NORM.DIST:S:2010 NORMDIST:C
NORMINV:C NORM.INV:S:2010 NORM.S.DIST:S:2010 NORMSDIST:C NORM.S.INV:S:2010 NORMSINV:C NOT:G NOW:D NPER:F NPV:F
NUMBERVALUE:T:2013
OCT2BIN:E OCT2DEC:E OCT2HEX:E ODD:M ODDFPRICE:F ODDFYIELD:F ODDLPRICE:F ODDLYIELD:F OFFSET:L OR:G
PDURATION:F:2013 PEARSON:S PERCENTILE.EXC:S:2010 PERCENTILE.INC:S:2010 PERCENTILE:C PERCENTOF:M:365
PERCENTRANK.EXC:S:2010 PERCENTRANK.INC:S:2010 PERCENTRANK:C PERMUT:S PERMUTATIONA:S:2013 PHI:S:2013 PHONETIC:T PI:M
PIVOTBY:L:365 PMT:F POISSON.DIST:S:2010 POISSON:C POWER:M PPMT:F PRICE:F PRICEDISC:F PRICEMAT:F PROB:S PRODUCT:M PROPER:T PV:F
QUARTILE:C QUARTILE.EXC:S:2010 QUARTILE.INC:S:2010 QUOTIENT:M
RADIANS:M RAND:M RANDARRAY:M:2021 RANDBETWEEN:M RANK.AVG:S:2010 RANK.EQ:S:2010 RANK:C RATE:F RECEIVED:F REDUCE:G:2024
REGEXEXTRACT:T:365 REGEXREPLACE:T:365 REGEXTEST:T:365 REGISTER.ID:A .RemoveFields:X:365 REPLACE:T REPLACEB:T REPT:T RIGHT:T
RIGHTB:T ROMAN:M ROUND:M ROUNDDOWN:M ROUNDUP:M ROW:L ROWS:L RRI:F:2013 RSQ:S RTD:L
SCAN:G:2024 SEARCH:T SEARCHB:T SEC:M:2013 SECH:M:2013 SECOND:D SEQUENCE:M:2021 SERIESSUM:M .SetEntityText:X:365
.SetFields:X:365 .SetIcon:X:365 .SetNumberFormat:X:365 SHEET:I:2013 SHEETS:I:2013 SIGN:M SIN:M SINH:M SKEW:S SKEW.P:S:2013
SLN:F SLOPE:S SMALL:S SORT:L:2021 SORTBY:L:2021 SQRT:M SQRTPI:M STANDARDIZE:S STDEV:C STDEV.P:S:2010 STDEV.S:S:2010
STDEVA:S STDEVP:C STDEVPA:S STEYX:S STOCKHISTORY:F:365 SUBSTITUTE:T SUBTOTAL:M SUM:M SUMIF:M SUMIFS:M:2007 SUMPRODUCT:M
SUMSQ:M SUMX2MY2:M SUMX2PY2:M SUMXMY2:M SWITCH:G:2019 SYD:F
T:T TAN:M TANH:M TAKE:L:2024 TBILLEQ:F TBILLPRICE:F TBILLYIELD:F T.DIST:S:2010 T.DIST.2T:S:2010 T.DIST.RT:S:2010 TDIST:C
TEXT:T TEXTAFTER:T:2024 TEXTBEFORE:T:2024 TEXTJOIN:T:2019 TEXTSPLIT:T:2024 TIME:D TIMEVALUE:D T.INV:S:2010 T.INV.2T:S:2010
TINV:C TOCOL:L:2024 TOROW:L:2024 TODAY:D TRANSLATE:T:365 TRANSPOSE:L TREND:S TRIM:T TRIMMEAN:S TRIMRANGE:L:365 TRUE:G
TRUNC:M T.TEST:S:2010 TTEST:C TYPE:I
UNICHAR:T:2013 UNICODE:T:2013 UNIQUE:L:2021 UPPER:T
VALUE:T VALUETOTEXT:T:2021 VAR:C VAR.P:S:2010 VAR.S:S:2010 VARA:S VARP:C VARPA:S VDB:F VLOOKUP:L VSTACK:L:2024
WEBSERVICE:W:2013 WEEKDAY:D WEEKNUM:D WEIBULL:C WEIBULL.DIST:S:2010 WORKDAY:D WORKDAY.INTL:D:2010 WRAPCOLS:L:2024
WRAPROWS:L:2024
XIRR:F XLOOKUP:L:2021 XMATCH:L:2021 XNPV:F XOR:G:2013
YEAR:D YEARFRAC:D YIELD:F YIELDDISC:F YIELDMAT:F
Z.TEST:S:2010 ZTEST:C
`

// Not on Microsoft's alphabetical page. From general knowledge, unverified.
const SUPPLEMENT = `
USDOLLAR:T COPILOT:T:365 IMPORTTEXT:L:365 IMPORTCSV:L:365
`

function parse(table: string, listed: boolean): ExcelFunction[] {
  return table.trim().split(/\s+/).map((entry) => {
    const [name, category, since] = entry.split(':')
    return { name, category: CATEGORY[category], since: (since ?? 'pre-2007') as ExcelVersion, listed }
  })
}

export const EXCEL_FUNCTIONS: ExcelFunction[] = [...parse(LISTED, true), ...parse(SUPPLEMENT, false)]

/**
 * Excel functions this app deliberately does not provide, with the reason.
 * The audit fails if a function is neither implemented nor listed here.
 */
export const NOT_SUPPORTED: Record<string, string> = {
  CUBEKPIMEMBER: 'Needs a connection to an OLAP cube (SQL Server Analysis Services); there is no such server in a browser.',
  CUBEMEMBER: 'Needs a connection to an OLAP cube.',
  CUBEMEMBERPROPERTY: 'Needs a connection to an OLAP cube.',
  CUBERANKEDMEMBER: 'Needs a connection to an OLAP cube.',
  CUBESET: 'Needs a connection to an OLAP cube.',
  CUBESETCOUNT: 'Needs a connection to an OLAP cube.',
  RTD: 'Reads from a COM real-time data server installed on Windows.',
  CALL: 'Calls a procedure in a native DLL.',
  'REGISTER.ID': 'Registers a procedure in a native DLL.',
  ENTITY: 'Creates a linked data type (entity) value; this app has no entity cell values.',
  FORMATNUMBER: 'Returns a value carrying its own number format; cell values here cannot carry a format.',
  '.GetFieldNames': 'Method of an entity value; this app has no entity cell values.',
  '.GetFields': 'Method of an entity value; this app has no entity cell values.',
  '.GetFieldValues': 'Method of an entity value; this app has no entity cell values.',
  '.HasField': 'Method of an entity value; this app has no entity cell values.',
  '.RemoveFields': 'Method of an entity value; this app has no entity cell values.',
  '.SetEntityText': 'Method of an entity value; this app has no entity cell values.',
  '.SetFields': 'Method of an entity value; this app has no entity cell values.',
  '.SetIcon': 'Method of an entity value; this app has no entity cell values.',
  '.SetNumberFormat': 'Method of an entity value; this app has no entity cell values.',
  TRANSLATE: 'Calls the Microsoft Translator service; there is no translation service behind this app yet (candidate for the AI phase).',
  DETECTLANGUAGE: 'Calls the Microsoft Translator service; there is no language service behind this app yet (candidate for the AI phase).',
  COPILOT: 'Calls Microsoft 365 Copilot. The roadmap has its own =AI() function for this.',
  IMPORTTEXT: 'Reads a file from disk or a URL into the grid; planned with the big-data import work, not as a formula yet.',
  IMPORTCSV: 'Reads a file from disk or a URL into the grid; planned with the big-data import work, not as a formula yet.',
}

/**
 * Functions that are implemented here but whose behaviour could not be checked against
 * Excel itself. Printed by the audit so the caveat travels with the coverage numbers.
 */
export const CAVEATS: Record<string, string> = {
  'FORECAST.ETS': 'Exact on series an additive trend-plus-season model fits exactly. On noisy data the smoothing weights are chosen by this app\'s own optimiser (Excel\'s is unpublished), so forecasts are close to Excel\'s, not identical. No Excel reference values were available.',
  'FORECAST.ETS.CONFINT': 'Uses the standard analytic prediction interval of the equivalent state-space model. Excel\'s method is unpublished; expect the same order of magnitude, not the same digits.',
  'FORECAST.ETS.SEASONALITY': 'Detects the period from the autocorrelation of the detrended series. Agrees with Excel on clear patterns; may differ on weak or ambiguous ones.',
  'FORECAST.ETS.STAT': 'Alpha, Beta and Gamma come from this app\'s optimiser, so they and the error measures differ from Excel\'s on noisy data. For month-spaced dates statistic 8 (step) is reported in months.',
  GROUPBY: 'Layout for the common cases follows Excel. Not checked against Excel: the text of generated headers ("Row Field 1", "Value 1"), subtotal row labels, and field_relationship (accepted, ignored).',
  PIVOTBY: 'As GROUPBY, plus: subtotals (total depth 2) give grand totals only, and the position of shown field headers is this app\'s choice.',
  WEBSERVICE: 'Returns #VALUE! until the app calls configureWebService({ enabled: true }): a formula that fetches a URL built from cell contents would leak data from any workbook as soon as it is opened. When enabled, browsers still block most cross-origin addresses (CORS).',
  FIELDVALUE: 'Reads Stocks and Geography cells converted with Data > Stocks / Geography (src/linked), as does the dot syntax =A2.Price. An unknown field gives #VALUE! (Excel: #FIELD!, an error value Univer lacks); a known field without data gives #N/A. Other entity values (ENTITY, rich values from Excel files) are not supported.',
  ISOMITTED: 'TRUE for an argument passed empty, f(1,), and for one left off entirely, f(1), when the LAMBDA is written in the formula or named by LET (the call is rewritten for the engine, see src/functions/rewrite.ts). A LAMBDA stored as a defined name still needs the empty argument written out.',
  INFO: '"directory" and "origin" return #N/A (no meaning in a browser); "release" returns "16.0"; "osversion" is derived from the browser, so its text differs from desktop Excel\'s.',
  PHONETIC: 'Returns the text unchanged; cells here store no furigana.',
  TRIMRANGE: 'A range that is entirely blank returns #REF!; Excel\'s result for that case was not checked.',
  CUBEVALUE: 'Lite: only the workbook\'s own data model ("ThisWorkbookDataModel"; other connections give #NAME?), one [Measures].[Name] member plus simple [Table].[Column].&[Value] members (several on one column mean any of them). No sets, CUBEMEMBER cells or other OLAP servers. Evaluated by the DAX measure engine (src/data/model/dax).',
}
