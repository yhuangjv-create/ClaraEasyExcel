"""Complete offline Excel function catalog with truthful generic entry.

Source: Microsoft Support, "Excel functions (alphabetical)", reviewed 2026-12-04.
The official table has 517 function rows. Seven rows list two spellings (for
example ``FIND, FINDB``), so expanding them yields 524 function names. The
page's visible ``BETA.INVn`` label is corrected to Excel's actual BETA.INV name.
Entity methods beginning with a dot are not worksheet functions and are excluded.

Only names are catalogued. Argument signatures, descriptions, and version support
are deliberately not invented: generic entry asks for the exact arguments shown
by the user's installed Excel. Existing bespoke guided formulas always win.
"""
from __future__ import annotations

from mkr.formulas.base import ArgStep, FormulaBase, get_formula, register

OFFICIAL_CATALOG_URL = "https://support.microsoft.com/en-us/excel/excel-functions-alphabetical"
OFFICIAL_CATALOG_ROWS = 517

_OFFICIAL_NAMES = """
ABS
ACCRINT
ACCRINTM
ACOS
ACOSH
ACOT
ACOTH
AGGREGATE
ADDRESS
AMORDEGRC
AMORLINC
AND
ARABIC
AREAS
ARRAYTOTEXT
ASC
ASIN
ASINH
ATAN
ATAN2
ATANH
AVEDEV
AVERAGE
AVERAGEA
AVERAGEIF
AVERAGEIFS
BAHTTEXT
BASE
BESSELI
BESSELJ
BESSELK
BESSELY
BETADIST
BETA.DIST
BETAINV
BETA.INV
BIN2DEC
BIN2HEX
BIN2OCT
BINOMDIST
BINOM.DIST
BINOM.DIST.RANGE
BINOM.INV
BITAND
BITLSHIFT
BITOR
BITRSHIFT
BITXOR
BYCOL
BYROW
CALL
CEILING
CEILING.MATH
CEILING.PRECISE
CELL
CHAR
CHIDIST
CHIINV
CHITEST
CHISQ.DIST
CHISQ.DIST.RT
CHISQ.INV
CHISQ.INV.RT
CHISQ.TEST
CHOOSE
CHOOSECOLS
CHOOSEROWS
CLEAN
CODE
COLUMN
COLUMNS
COMBIN
COMBINA
COMPLEX
CONCAT
CONCATENATE
CONFIDENCE
CONFIDENCE.NORM
CONFIDENCE.T
CONVERT
CORREL
COS
COSH
COT
COTH
COUNT
COUNTA
COUNTBLANK
COUNTIF
COUNTIFS
COUPDAYBS
COUPDAYS
COUPDAYSNC
COUPNCD
COUPNUM
COUPPCD
COVAR
COVARIANCE.P
COVARIANCE.S
CRITBINOM
CSC
CSCH
CUBEKPIMEMBER
CUBEMEMBER
CUBEMEMBERPROPERTY
CUBERANKEDMEMBER
CUBESET
CUBESETCOUNT
CUBEVALUE
CUMIPMT
CUMPRINC
DATE
DATEDIF
DATEVALUE
DAVERAGE
DAY
DAYS
DAYS360
DB
DBCS
DCOUNT
DCOUNTA
DDB
DEC2BIN
DEC2HEX
DEC2OCT
DECIMAL
DEGREES
DELTA
DETECTLANGUAGE
DEVSQ
DGET
DISC
DMAX
DMIN
DOLLAR
DOLLARDE
DOLLARFR
DPRODUCT
DROP
DSTDEV
DSTDEVP
DSUM
DURATION
DVAR
DVARP
EDATE
EFFECT
ENCODEURL
ENTITY
EOMONTH
ERF
ERF.PRECISE
ERFC
ERFC.PRECISE
ERROR.TYPE
EUROCONVERT
EVEN
EXACT
EXP
EXPAND
EXPON.DIST
EXPONDIST
FACT
FACTDOUBLE
FALSE
F.DIST
FDIST
F.DIST.RT
FIELDVALUE
FILTER
FILTERXML
FIND
FINDB
F.INV
F.INV.RT
FINV
FISHER
FISHERINV
FIXED
FLOOR
FLOOR.MATH
FLOOR.PRECISE
FORECAST
FORECAST.ETS
FORECAST.ETS.CONFINT
FORECAST.ETS.SEASONALITY
FORECAST.ETS.STAT
FORECAST.LINEAR
FORMATNUMBER
FORMULATEXT
FREQUENCY
F.TEST
FTEST
FV
FVSCHEDULE
GAMMA
GAMMA.DIST
GAMMADIST
GAMMA.INV
GAMMAINV
GAMMALN
GAMMALN.PRECISE
GAUSS
GCD
GEOMEAN
GESTEP
GETPIVOTDATA
GROUPBY
GROWTH
HARMEAN
HEX2BIN
HEX2DEC
HEX2OCT
HLOOKUP
HOUR
HSTACK
HYPERLINK
HYPGEOM.DIST
HYPGEOMDIST
IF
IFERROR
IFNA
IFS
IMABS
IMAGE
IMAGINARY
IMARGUMENT
IMCONJUGATE
IMCOS
IMCOSH
IMCOT
IMCSC
IMCSCH
IMDIV
IMEXP
IMLN
IMLOG10
IMLOG2
IMPOWER
IMPRODUCT
IMREAL
IMSEC
IMSECH
IMSIN
IMSINH
IMSQRT
IMSUB
IMSUM
IMTAN
INDEX
INDIRECT
INFO
INT
INTERCEPT
INTRATE
IPMT
IRR
ISBLANK
ISERR
ISERROR
ISEVEN
ISFORMULA
ISLOGICAL
ISNA
ISNONTEXT
ISNUMBER
ISODD
ISOMITTED
ISREF
ISTEXT
ISO.CEILING
ISOWEEKNUM
ISPMT
JIS
KURT
LAMBDA
LARGE
LCM
LEFT
LEFTB
LEN
LENB
LET
LINEST
LN
LOG
LOG10
LOGEST
LOGINV
LOGNORM.DIST
LOGNORMDIST
LOGNORM.INV
LOOKUP
LOWER
MAKEARRAY
MAP
MATCH
MAX
MAXA
MAXIFS
MDETERM
MDURATION
MEDIAN
MID
MIDB
MIN
MINIFS
MINA
MINUTE
MINVERSE
MIRR
MMULT
MOD
MODE
MODE.MULT
MODE.SNGL
MONTH
MROUND
MULTINOMIAL
MUNIT
N
NA
NEGBINOM.DIST
NEGBINOMDIST
NETWORKDAYS
NETWORKDAYS.INTL
NOMINAL
NORM.DIST
NORMDIST
NORMINV
NORM.INV
NORM.S.DIST
NORMSDIST
NORM.S.INV
NORMSINV
NOT
NOW
NPER
NPV
NUMBERVALUE
OCT2BIN
OCT2DEC
OCT2HEX
ODD
ODDFPRICE
ODDFYIELD
ODDLPRICE
ODDLYIELD
OFFSET
OR
PDURATION
PEARSON
PERCENTILE.EXC
PERCENTILE.INC
PERCENTILE
PERCENTOF
PERCENTRANK.EXC
PERCENTRANK.INC
PERCENTRANK
PERMUT
PERMUTATIONA
PHI
PHONETIC
PI
PIVOTBY
PMT
POISSON.DIST
POISSON
POWER
PPMT
PRICE
PRICEDISC
PRICEMAT
PROB
PRODUCT
PROPER
PV
QUARTILE
QUARTILE.EXC
QUARTILE.INC
QUOTIENT
RADIANS
RAND
RANDARRAY
RANDBETWEEN
RANK.AVG
RANK.EQ
RANK
RATE
RECEIVED
REDUCE
REGEXEXTRACT
REGEXREPLACE
REGEXTEST
REGISTER.ID
REPLACE
REPLACEB
REPT
RIGHT
RIGHTB
ROMAN
ROUND
ROUNDDOWN
ROUNDUP
ROW
ROWS
RRI
RSQ
RTD
SCAN
SEARCH
SEARCHB
SEC
SECH
SECOND
SEQUENCE
SERIESSUM
SHEET
SHEETS
SIGN
SIN
SINH
SKEW
SKEW.P
SLN
SLOPE
SMALL
SORT
SORTBY
SQRT
SQRTPI
STANDARDIZE
STDEV
STDEV.P
STDEV.S
STDEVA
STDEVP
STDEVPA
STEYX
STOCKHISTORY
SUBSTITUTE
SUBTOTAL
SUM
SUMIF
SUMIFS
SUMPRODUCT
SUMSQ
SUMX2MY2
SUMX2PY2
SUMXMY2
SWITCH
SYD
T
TAN
TANH
TAKE
TBILLEQ
TBILLPRICE
TBILLYIELD
T.DIST
T.DIST.2T
T.DIST.RT
TDIST
TEXT
TEXTAFTER
TEXTBEFORE
TEXTJOIN
TEXTSPLIT
TIME
TIMEVALUE
T.INV
T.INV.2T
TINV
TOCOL
TOROW
TODAY
TRANSLATE
TRANSPOSE
TREND
TRIM
TRIMMEAN
TRIMRANGE
TRUE
TRUNC
T.TEST
TTEST
TYPE
UNICHAR
UNICODE
UNIQUE
UPPER
VALUE
VALUETOTEXT
VAR
VAR.P
VAR.S
VARA
VARP
VARPA
VDB
VLOOKUP
VSTACK
WEBSERVICE
WEEKDAY
WEEKNUM
WEIBULL
WEIBULL.DIST
WORKDAY
WORKDAY.INTL
WRAPCOLS
WRAPROWS
XIRR
XLOOKUP
XMATCH
XNPV
XOR
YEAR
YEARFRAC
YIELD
YIELDDISC
YIELDMAT
Z.TEST
ZTEST
"""

OFFICIAL_FUNCTION_NAMES = tuple(_OFFICIAL_NAMES.split())


class GenericFormula(FormulaBase):
    """One raw-argument wizard; no unverified per-function signature claims."""

    is_generic = True

    def __init__(self, name: str) -> None:
        self.name = name
        self.zh_name = f"{name} · 官方函数目录"
        self.en_name = f"{name} · Official function catalog"
        self.zh_desc = "Microsoft 官方目录条目；参数和可用版本以当前 Excel 为准。"
        self.en_desc = "Microsoft catalog entry; arguments and availability depend on the installed Excel."
        self.zh_syntax = f"{name}(按当前 Excel 的函数提示填写参数)"
        self.en_syntax = f"{name}(arguments as prompted by the installed Excel)"
        self.zh_example = f"={name}(参数…)"
        self.en_example = f"={name}(arguments…)"
        self.zh_tips = [
            "这是通用参数录入，不是已定制的一步步专用向导；不会猜测参数个数、顺序或可选值。",
            "请按当前 Excel 的函数提示填写；文本使用英文双引号，零参数函数可留空。",
        ]
        self.en_tips = [
            "This is generic argument entry, not a bespoke step-by-step wizard; argument counts, order, "
            "and choices are never guessed.",
            "Follow the installed Excel's function prompt; use ASCII quotes for text and leave zero-argument "
            "functions empty.",
        ]

    def args(self) -> list[ArgStep]:
        return [
            ArgStep(
                key="arguments",
                zh_label="② 函数参数（原样填写）",
                en_label="② Function arguments (entered verbatim)",
                zh_hint=(
                    "只填括号内的参数，用英文逗号分隔；不要重复函数名和括号。"
                    "参数个数、顺序、默认值及版本支持请以当前 Excel 的函数提示为准；零参数函数留空。"
                ),
                en_hint=(
                    "Enter only the arguments inside the parentheses, separated by ASCII commas; do not repeat "
                    "the function name or parentheses. Follow the installed Excel for argument count, order, "
                    "defaults, and version support. Leave empty for a zero-argument function."
                ),
                default="",
                kind="text",
            )
        ]

    def build(self, **kwargs) -> str:
        arguments = str(kwargs.get("arguments", "")).strip()
        return f"{self.name}({arguments})"


# Guided formulas and their aliases are imported first by formulas/__init__.py.
for _name in OFFICIAL_FUNCTION_NAMES:
    if get_formula(_name) is None:
        register(_name)(GenericFormula(_name))
