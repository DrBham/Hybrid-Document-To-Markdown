"""Turn the stored tokens of Excel formulas (.xls of every version and .xlsb) and R1C1 text back into A1 formulas."""
import re
from struct import error, unpack_from

from openpyxl.utils import get_column_letter

# The functions by their number in the file; ":2" is the count of arguments when it is fixed, "3" skips three numbers.
_TABLE = (
    "COUNT IF ISNA:1 ISERROR:1 SUM AVERAGE MIN MAX ROW COLUMN NA:0 NPV STDEV DOLLAR FIXED SIN:1 COS:1 TAN:1 ATAN:1 "
    "PI:0 SQRT:1 EXP:1 LN:1 LOG10:1 ABS:1 INT:1 SIGN:1 ROUND:2 LOOKUP INDEX REPT:2 MID:3 LEN:1 VALUE:1 TRUE:0 FALSE:0 "
    "AND OR NOT:1 MOD:2 DCOUNT:3 DSUM:3 DAVERAGE:3 DMIN:3 DMAX:3 DSTDEV:3 VAR DVAR:3 TEXT:2 LINEST TREND LOGEST "
    "GROWTH 3 PV FV NPER PMT RATE MIRR:3 IRR RAND:0 MATCH DATE:3 TIME:3 DAY:1 MONTH:1 YEAR:1 WEEKDAY HOUR:1 MINUTE:1 "
    "SECOND:1 NOW:0 AREAS:1 ROWS:1 COLUMNS:1 OFFSET 3 SEARCH TRANSPOSE:1 2 TYPE:1 10 ATAN2:2 ASIN:1 "
    "ACOS:1 CHOOSE HLOOKUP VLOOKUP 2 ISREF:1 3 LOG 1 CHAR:1 LOWER:1 UPPER:1 PROPER:1 LEFT RIGHT EXACT:2 TRIM:1 "
    "REPLACE:4 SUBSTITUTE CODE:1 2 FIND CELL ISERR:1 ISTEXT:1 ISNUMBER:1 ISBLANK:1 T:1 N:1 8 DATEVALUE:1 TIMEVALUE:1 "
    "SLN:3 SYD:4 DDB 3 INDIRECT 13 CLEAN:1 MDETERM:1 MINVERSE:1 MMULT:2 1 IPMT PPMT COUNTA 13 PRODUCT FACT:1 4 "
    "DPRODUCT:3 ISNONTEXT:1 2 STDEVP VARP DSTDEVP:3 DVARP:3 TRUNC ISLOGICAL:1 DCOUNTA:3 4 USDOLLAR FINDB SEARCHB "
    "REPLACEB:4 LEFTB RIGHTB MIDB:3 LENB:1 ROUNDUP:2 ROUNDDOWN:2 ASC:1 DBCS:1 RANK 2 ADDRESS DAYS360 TODAY:0 VDB 4 "
    "MEDIAN SUMPRODUCT SINH:1 COSH:1 TANH:1 ASINH:1 ACOSH:1 ATANH:1 DGET:3 8 INFO:1 2 DB 4 FREQUENCY:2 8 ERROR.TYPE:1 "
    "7 AVEDEV BETADIST GAMMALN:1 BETAINV BINOMDIST:4 CHIDIST:2 CHIINV:2 COMBIN:2 CONFIDENCE:3 CRITBINOM:3 EVEN:1 "
    "EXPONDIST:3 FDIST:3 FINV:3 FISHER:1 FISHERINV:1 FLOOR:2 GAMMADIST:4 GAMMAINV:3 CEILING:2 HYPGEOMDIST:4 "
    "LOGNORMDIST:3 LOGINV:3 NEGBINOMDIST:3 NORMDIST:4 NORMSDIST:1 NORMINV:3 NORMSINV:1 STANDARDIZE:3 ODD:1 PERMUT:2 "
    "POISSON:3 TDIST:3 WEIBULL:4 SUMXMY2:2 SUMX2MY2:2 SUMX2PY2:2 CHITEST:2 CORREL:2 COVAR:2 FORECAST:3 FTEST:2 "
    "INTERCEPT:2 PEARSON:2 RSQ:2 STEYX:2 SLOPE:2 TTEST:4 PROB DEVSQ GEOMEAN HARMEAN SUMSQ KURT SKEW ZTEST LARGE:2 "
    "SMALL:2 QUARTILE:2 PERCENTILE:2 PERCENTRANK MODE TRIMMEAN:2 TINV:2 3 CONCATENATE POWER:2 4 RADIANS:1 DEGREES:1 "
    "SUBTOTAL SUMIF COUNTIF:2 COUNTBLANK:1 2 ISPMT:4 DATEDIF:3 DATESTRING:1 NUMBERSTRING:2 ROMAN 3 GETPIVOTDATA:2 "
    "HYPERLINK PHONETIC:1 AVERAGEA MAXA MINA STDEVPA VARPA STDEVA VARA BAHTTEXT:1 THAIDAYOFWEEK:1 THAIDIGIT:1 "
    "THAIMONTHOFYEAR:1 THAINUMSOUND:1 THAINUMSTRING:1 THAISTRINGLENGTH:1 ISTHAIDIGIT:1 ROUNDBAHTDOWN:1 ROUNDBAHTUP:1 "
    "THAIYEAR:1 RTD CUBEVALUE CUBEMEMBER CUBEMEMBERPROPERTY:3 CUBERANKEDMEMBER HEX2BIN HEX2DEC:1 HEX2OCT DEC2BIN "
    "DEC2HEX DEC2OCT OCT2BIN OCT2HEX OCT2DEC:1 BIN2DEC:1 BIN2OCT BIN2HEX IMSUB:2 IMDIV:2 IMPOWER:2 IMABS:1 IMSQRT:1 "
    "IMLN:1 IMLOG2:1 IMLOG10:1 IMSIN:1 IMCOS:1 IMEXP:1 IMARGUMENT:1 IMCONJUGATE:1 IMAGINARY:1 IMREAL:1 COMPLEX IMSUM "
    "IMPRODUCT SERIESSUM:4 FACTDOUBLE:1 SQRTPI:1 QUOTIENT:2 DELTA GESTEP ISEVEN:1 ISODD:1 MROUND:2 ERF ERFC:1 "
    "BESSELJ:2 BESSELK:2 BESSELY:2 BESSELI:2 XIRR XNPV:3 PRICEMAT YIELDMAT INTRATE RECEIVED DISC PRICEDISC YIELDDISC "
    "TBILLEQ:3 TBILLPRICE:3 TBILLYIELD:3 PRICE YIELD DOLLARDE:2 DOLLARFR:2 NOMINAL:2 EFFECT:2 CUMPRINC:6 CUMIPMT:6 "
    "EDATE:2 EOMONTH:2 YEARFRAC COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD DURATION MDURATION ODDLPRICE "
    "ODDLYIELD ODDFPRICE ODDFYIELD RANDBETWEEN:2 WEEKNUM AMORDEGRC AMORLINC CONVERT:3 ACCRINT ACCRINTM WORKDAY "
    "NETWORKDAYS GCD MULTINOMIAL LCM FVSCHEDULE:2 CUBEKPIMEMBER CUBESET CUBESETCOUNT:1 IFERROR:2 COUNTIFS SUMIFS "
    "AVERAGEIF AVERAGEIFS"
)


def _functions():
    number, table = 0, {}
    for word in _TABLE.split():
        if word.isdigit():
            number += int(word)
            continue
        name, _, count = word.partition(":")
        table[number] = name, int(count) if count else None
        number += 1
    return table


_FUNCTIONS = _functions()
_CUSTOM = 255  # the first argument is the name of the function
ERRORS = {0: "#NULL!", 7: "#DIV/0!", 15: "#VALUE!", 23: "#REF!", 29: "#NAME?", 36: "#NUM!", 42: "#N/A", 43: "#GETTING_DATA"}
_OPERATORS = {3: ("+", 3), 4: ("-", 3), 5: ("*", 4), 6: ("/", 4), 7: ("^", 5), 8: ("&", 2), 9: ("<", 1), 10: ("<=", 1),
              11: ("=", 1), 12: (">=", 1), 13: (">", 1), 14: ("<>", 1), 15: (" ", 9), 16: (",", 8), 17: (":", 10)}
_PERCENT, _SIGN, _UNION, _ATOM = 6, 7, 8, 11
MAX_TOKENS, MAX_TEXT = 16384, 8192  # as Excel limits them
_FUTURE = re.compile(r"^(?:_xl(?:fn|ws|l|udf|pm|nm)\.)+")  # marks functions and names newer than the file format
_PLAIN_SHEET = re.compile(r"(?!\d|[A-Za-z]{1,3}\d+$|[Rr]?\d*[Cc]?\d*$)[\w.]+")


class Unreadable(ValueError):
    """A formula with a part this module does not know exactly: no formula is better than a wrong one."""


def plain_name(name):
    return _FUTURE.sub("", name)


def sheet_prefix(first, last=None, book=""):
    """``Sheet1!`` with the quotes Excel needs."""
    name = (f"[{book}]" if book else "") + first + (f":{last}" if last and last != first else "")
    if not book and _PLAIN_SHEET.fullmatch(first) and (not last or _PLAIN_SHEET.fullmatch(last)):
        return name + "!"
    return "'" + name.replace("'", "''") + "'!"


class _Shape:
    """Sizes of the addresses in one version of the format."""

    def __init__(self, version):
        self.version = version
        self.rows, self.columns = {8: (65536, 256), 12: (1048576, 16384)}.get(version, (16384, 256))
        self.cell = {8: 4, 12: 6}.get(version, 3)
        self.sheet = 14 if version in (5, 7) else 2
        self.array, self.mem = {2: 6, 12: 14}.get(version, 7), 6 if version > 2 else 4

    def corners(self, data, position, area):
        """(row, column, relative row, relative column) of the first and, for an area, the last cell."""
        count = 2 if area else 1
        if self.version < 8:
            rows = unpack_from(f"<{count}H", data, position)
            columns = unpack_from(f"<{count}B", data, position + 2 * count)
            return [(row & 0x3FFF, column, row >> 15, row >> 14 & 1) for row, column in zip(rows, columns)]
        rows = unpack_from("<" + ("H" if self.version == 8 else "I") * count, data, position)
        columns = unpack_from(f"<{count}H", data, position + (2 if self.version == 8 else 4) * count)
        return [(row, column & 0x3FFF, column >> 15, column >> 14 & 1) for row, column in zip(rows, columns)]


_SHAPES = {version: _Shape(version) for version in (2, 3, 4, 5, 7, 8, 12)}


def _address(shape, corners, base=None):
    """``$A1:B$2`` for one or two corners; ``base`` turns the offsets of a shared formula into cells."""
    if base is not None:
        corners = [((row + base[0]) % shape.rows if row_relative else row,
                    (column + base[1]) % shape.columns if column_relative else column, row_relative, column_relative)
                   for row, column, row_relative, column_relative in corners]
    texts = [("" if column_relative else "$") + get_column_letter(column + 1) for _, column, _, column_relative in corners]
    lines = [("" if row_relative else "$") + str(row + 1) for row, _, row_relative, _ in corners]
    if len(corners) == 1:
        return texts[0] + lines[0]
    (top, left, *_), (bottom, right, *_) = corners
    if top == 0 and bottom == shape.rows - 1:
        return ":".join(texts)
    if left == 0 and right == shape.columns - 1:
        return ":".join(lines)
    return ":".join(column + line for column, line in zip(texts, lines))


def _wrapped(operand, rank):
    return operand[0] if operand[1] >= rank else f"({operand[0]})"


def _array(shape, extra, position, text):
    """An array constant from the data behind the tokens, and where that data ends."""
    if shape.version == 12:
        columns, rows = unpack_from("<II", extra, position)
        position += 8
    else:
        columns, rows = unpack_from("<BH", extra, position)
        columns, rows, position = columns + 1 if shape.version == 8 else columns or 256, rows + 1, position + 3
    if columns * rows > 65536:
        raise Unreadable
    lines = []
    for _ in range(rows):
        line = []
        for _ in range(columns):
            # .xlsb counts the kinds number, text, truth value, error from 0; .xls as 1, 2, 4, 16 with 0 for an empty one.
            kind, size = extra[position], 8
            kind = {0: 1, 1: 2, 2: 4, 4: 16}.get(kind) if shape.version == 12 else kind
            position += 1
            if kind == 1:
                line.append(number_literal(unpack_from("<d", extra, position)[0]))
            elif kind == 2:
                value, end = text(extra, position, 2)
                line.append('"' + value.replace('"', '""') + '"')
                size = end - position
            elif kind == 4:
                line.append("TRUE" if extra[position] else "FALSE")
                size = 1 if shape.version == 12 else 8
            elif kind == 16:
                line.append(ERRORS[extra[position]])
                size = 4 if shape.version == 12 else 8
            elif kind == 0:
                line.append("")
            else:
                raise Unreadable
            position += size
        lines.append(",".join(line))
    return "{" + ";".join(lines) + "}", position


def number_literal(value):
    return str(int(value)) if value == int(value) and abs(value) < 1e15 else f"{value:.15g}".upper()


def formula_text(tokens, extra, version, book, cell, *, shared=False):
    """The text of a formula without "="; ``book`` names its sheets and names, ``cell`` is (row, column).

    Raises Unreadable, never guesses. ``shared`` tokens hold offsets from the cell.
    """
    try:
        return _formula_text(tokens, extra, _SHAPES[version], book, cell, shared)
    except (error, LookupError, ValueError, OverflowError, TypeError) as exc:
        raise Unreadable from exc


def _formula_text(tokens, extra, shape, book, cell, shared):
    version, stack, gaps = shape.version, [], {}
    position, extra_position, end = 0, 0, len(tokens)
    if not 0 < end <= MAX_TOKENS:
        raise Unreadable

    def gap(*kinds):
        """Spaces and line breaks typed in front of the next part."""
        if not gaps:
            return ""
        return "".join(("\n" if kind & 1 else " ") * gaps.pop(kind, 0) for kind in kinds)

    while position < end:
        code = tokens[position]
        kind = code & 0x1F | 0x20 if code & 0x60 else code
        position += 1
        if kind in _OPERATORS:
            sign, rank = _OPERATORS[kind]
            right, left = stack.pop(), stack.pop()
            stack.append((_wrapped(left, rank) + gap(1, 0) + sign + _wrapped(right, rank + 1), rank))
        elif kind in (0x12, 0x13):
            stack.append((gap(1, 0) + "+-"[kind - 0x12] + _wrapped(stack.pop(), _SIGN), _SIGN))
        elif kind == 0x14:
            stack.append((_wrapped(stack.pop(), _PERCENT) + gap(1, 0) + "%", _PERCENT))
        elif kind == 0x15:
            stack.append((gap(1, 0, 3, 2) + "(" + stack.pop()[0] + gap(5, 4) + ")", _ATOM))
        elif kind == 0x16:
            stack.append((gap(1, 0), _ATOM))
        elif kind == 0x17:
            value, position = book.text(tokens, position, 2 if version == 12 else 1)
            stack.append((gap(1, 0) + '"' + value.replace('"', '""') + '"', _ATOM))
        elif kind == 0x19:
            flags = tokens[position]
            data = unpack_from("<H" if version > 2 else "<B", tokens, position + 1)[0]
            position += 3 if version > 2 else 2
            if flags & 0x04:
                position += (data + 1) * (2 if version > 2 else 1)
            elif flags & 0x10:
                stack.append((gap(1, 0) + "SUM(" + _argument(stack.pop()) + gap(5, 4) + ")", _ATOM))
            elif flags & 0x40:
                gaps[data & 0xFF] = min(gaps.get(data & 0xFF, 0) + (data >> 8), 255)
        elif kind == 0x1C:
            stack.append((gap(1, 0) + ERRORS[tokens[position]], _ATOM))
            position += 1
        elif kind == 0x1D:
            stack.append((gap(1, 0) + ("TRUE" if tokens[position] else "FALSE"), _ATOM))
            position += 1
        elif kind == 0x1E:
            stack.append((gap(1, 0) + str(unpack_from("<H", tokens, position)[0]), _ATOM))
            position += 2
        elif kind == 0x1F:
            stack.append((gap(1, 0) + number_literal(unpack_from("<d", tokens, position)[0]), _ATOM))
            position += 8
        elif kind == 0x20:
            value, extra_position = _array(shape, extra, extra_position, book.text)
            stack.append((gap(1, 0) + value, _ATOM))
            position += shape.array
        elif kind in (0x21, 0x22):
            count = None
            if kind == 0x22:
                count = tokens[position] & 0x7F
                position += 1
            number = unpack_from("<H" if version > 3 else "<B", tokens, position)[0]
            position += 2 if version > 3 else 1
            if number == _CUSTOM and count:
                name, count = stack[-count][0], count - 1
            else:
                name, fixed = _FUNCTIONS[number]
                count = fixed if count is None else count
            if count is None or count > len(stack):
                raise Unreadable
            arguments = stack[len(stack) - count:]
            del stack[len(stack) - count - (number == _CUSTOM):]
            stack.append((gap(1, 0) + name + "(" + ",".join(map(_argument, arguments)) + gap(5, 4) + ")", _ATOM))
        elif kind == 0x23:
            number = unpack_from("<I" if version == 12 else "<H", tokens, position)[0]
            stack.append((gap(1, 0) + book.defined_name(number), _ATOM))
            position += {2: 7, 3: 10, 4: 10, 5: 14, 7: 14}.get(version, 4)
        elif kind in (0x24, 0x25, 0x2C, 0x2D):
            area = kind & 1
            corners = shape.corners(tokens, position, area)
            stack.append((gap(1, 0) + _address(shape, corners, cell if shared and kind >= 0x2C else None), _ATOM))
            position += shape.cell << area
        elif kind in (0x26, 0x27, 0x28):
            position += shape.mem
            if kind == 0x26:  # the evaluated areas are stored behind the tokens; the parts themselves follow here
                count = unpack_from("<I" if version == 12 else "<H", extra, extra_position)[0]
                extra_position += 4 + 16 * count if version == 12 else 2 + count * (8 if version == 8 else 6)
        elif kind in (0x29, 0x2E, 0x2F):
            position += 2 if version > 2 else 1
        elif kind in (0x2A, 0x2B):
            stack.append((gap(1, 0) + "#REF!", _ATOM))
            position += shape.cell << (kind & 1)
        elif kind == 0x39 and version > 4:
            sheet = unpack_from("<h" if version < 8 else "<H", tokens, position)[0]
            number = unpack_from("<I" if version == 12 else "<H", tokens, position + (10 if version < 8 else 2))[0]
            stack.append((gap(1, 0) + book.outside_name(sheet, number), _ATOM))
            position += 24 if version < 8 else 6
        elif kind in (0x3A, 0x3B, 0x3C, 0x3D) and version > 4:
            prefix = book.sheet_text(tokens, position)
            position += shape.sheet
            area = kind & 1
            target = "#REF!" if kind >= 0x3C else _address(
                shape, shape.corners(tokens, position, area), cell if shared else None)
            stack.append((gap(1, 0) + prefix + target, _ATOM))
            position += shape.cell << area
        else:
            raise Unreadable
    if len(stack) != 1 or position != end or len(stack[0][0]) > MAX_TEXT:
        raise Unreadable
    return stack[0][0]


def _argument(operand):
    return f"({operand[0]})" if operand[1] == _UNION else operand[0]


_R1C1 = re.compile(r"""("(?:[^"]|"")*"|'(?:[^']|'')*')|(?<![\w.\\])R(\d+|\[-?\d+\])?C(\d+|\[-?\d+\])?(?![\w(.])"""
                   r"""|(?<![\w.\\])(?:R(\d+|\[-?\d+\])|C(\d+|\[-?\d+\]))(?![\w(.\[])""", re.I)


def from_r1c1(text, row, column):
    """A formula in R1C1 notation, as XML spreadsheets store it, in A1 notation for the cell at (row, column)."""

    def part(value, here, limit):
        if value is None:
            return here, ""
        if value.startswith("["):
            return (here + int(value[1:-1])) % limit, ""
        return int(value) - 1, "$"

    def address(match):
        if match[1]:
            return match[1]
        if match[4] or match[5]:  # a whole row or column
            index, sign = part(match[4] or match[5], row if match[4] else column, 1048576 if match[4] else 16384)
            name = sign + (str(index + 1) if match[4] else get_column_letter(index + 1))
            return f"{name}:{name}"
        (line, line_sign), (letter, letter_sign) = part(match[2], row, 1048576), part(match[3], column, 16384)
        return letter_sign + get_column_letter(letter + 1) + line_sign + str(line + 1)

    try:
        text = _R1C1.sub(address, text)
    except ValueError as exc:
        raise Unreadable from exc
    return re.sub(r"(\$?[A-Z]+|\$?\d+):\1:(\$?[A-Z]+|\$?\d+):\2(?!\w)", r"\1:\2", text)
