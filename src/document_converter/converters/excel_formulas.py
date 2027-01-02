"""The text of Excel formulas, as Excel shows them: in A1 notation.

``formula_text`` rebuilds it from the tokens that .xls files of every version store (MS-XLS 2.5.198),
``convert_r1c1_formula`` from the R1C1 notation of XML spreadsheets. The readers of old workbooks use both.
"""
import re
from struct import error as StructError, unpack_from

from openpyxl.utils import get_column_letter

# The functions in the order of their numbers in the file. "ISNA:1" always has one argument, a name alone has a changing
# number of them; a number between the names skips that many unused function numbers.
_FUNCTION_TABLE = (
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


def _parse_function_table():
    """{number of a function: (its name, its fixed count of arguments or None)}."""
    number, functions = 0, {}
    for word in _FUNCTION_TABLE.split():
        if word.isdigit():
            number += int(word)
            continue
        name, _, argument_count = word.partition(":")
        functions[number] = name, int(argument_count) if argument_count else None
        number += 1
    return functions


_FUNCTION_BY_NUMBER = _parse_function_table()
_CUSTOM_FUNCTION = 255  # the first argument is the name of the function
ERROR_VALUES = {0: "#NULL!", 7: "#DIV/0!", 15: "#VALUE!", 23: "#REF!", 29: "#NAME?", 36: "#NUM!", 42: "#N/A",
                43: "#GETTING_DATA"}

# Token codes, without the bits that tell how Excel passes the value on.
# An operator with two operands: (its sign, its rank). A higher rank binds more strongly.
_BINARY_OPERATORS = {0x03: ("+", 3), 0x04: ("-", 3), 0x05: ("*", 4), 0x06: ("/", 4), 0x07: ("^", 5), 0x08: ("&", 2),
                     0x09: ("<", 1), 0x0A: ("<=", 1), 0x0B: ("=", 1), 0x0C: (">=", 1), 0x0D: (">", 1), 0x0E: ("<>", 1),
                     0x0F: (" ", 9), 0x10: (",", 8), 0x11: (":", 10)}
_RANK_PERCENT, _RANK_SIGN, _RANK_UNION, _RANK_OPERAND = 6, 7, 8, 11
_TOKEN_UNARY_PLUS, _TOKEN_UNARY_MINUS, _TOKEN_PERCENT, _TOKEN_PARENTHESES = 0x12, 0x13, 0x14, 0x15
_TOKEN_MISSING_ARGUMENT, _TOKEN_TEXT, _TOKEN_ERROR, _TOKEN_BOOLEAN = 0x16, 0x17, 0x1C, 0x1D
_TOKEN_INTEGER, _TOKEN_NUMBER, _TOKEN_ARRAY = 0x1E, 0x1F, 0x20
_TOKEN_ATTRIBUTE = 0x19
_TOKEN_FUNCTION, _TOKEN_VARIABLE_FUNCTION = 0x21, 0x22  # with a fixed and with a stored count of arguments
_TOKEN_NAME, _TOKEN_EXTERNAL_NAME = 0x23, 0x39
# References come in pairs: the even code is a single cell, the odd code after it an area.
_TOKEN_CELL, _TOKEN_AREA, _TOKEN_DELETED_CELL, _TOKEN_DELETED_AREA = 0x24, 0x25, 0x2A, 0x2B
_TOKEN_RELATIVE_CELL, _TOKEN_RELATIVE_AREA = 0x2C, 0x2D  # as offsets, in shared formulas
_TOKEN_SHEET_CELL, _TOKEN_SHEET_AREA, _TOKEN_DELETED_SHEET_CELL, _TOKEN_DELETED_SHEET_AREA = 0x3A, 0x3B, 0x3C, 0x3D
# Notes of Excel about areas that the tokens behind them calculate; they add nothing to the text.
_TOKEN_STORED_AREAS, _TOKEN_AREAS_ERROR, _TOKEN_AREAS_TOO_LARGE, _TOKEN_AREAS_FUNCTION = 0x26, 0x27, 0x28, 0x29
_TOKEN_RELATIVE_AREAS, _TOKEN_RELATIVE_AREAS_TOO_LARGE = 0x2E, 0x2F

_CONSTANT_TOKENS = {_TOKEN_MISSING_ARGUMENT, _TOKEN_TEXT, _TOKEN_ERROR, _TOKEN_BOOLEAN, _TOKEN_INTEGER, _TOKEN_NUMBER,
                    _TOKEN_ARRAY}
_REFERENCE_TOKENS = {_TOKEN_CELL, _TOKEN_AREA, _TOKEN_DELETED_CELL, _TOKEN_DELETED_AREA, _TOKEN_RELATIVE_CELL,
                     _TOKEN_RELATIVE_AREA}
_SHEET_REFERENCE_TOKENS = {_TOKEN_SHEET_CELL, _TOKEN_SHEET_AREA, _TOKEN_DELETED_SHEET_CELL, _TOKEN_DELETED_SHEET_AREA}
_EVALUATED_AREA_TOKENS = {_TOKEN_STORED_AREAS, _TOKEN_AREAS_ERROR, _TOKEN_AREAS_TOO_LARGE, _TOKEN_AREAS_FUNCTION,
                          _TOKEN_RELATIVE_AREAS, _TOKEN_RELATIVE_AREAS_TOO_LARGE}

_ATTRIBUTE_CHOOSE, _ATTRIBUTE_SUM, _ATTRIBUTE_SPACE = 0x04, 0x10, 0x40  # flags of an attribute token
# Kinds of typed white space by its place, in the order of the text: odd numbers are line breaks, even ones spaces.
_BEFORE_TOKEN, _BEFORE_OPENING, _BEFORE_CLOSING = (1, 0), (3, 2), (5, 4)
_ARRAY_EMPTY, _ARRAY_NUMBER, _ARRAY_TEXT, _ARRAY_BOOLEAN, _ARRAY_ERROR = 0, 1, 2, 4, 16

MAX_TOKEN_BYTES, MAX_FORMULA_LENGTH = 16384, 8192  # as Excel limits them
_XLSX_ROW_COUNT, _XLSX_COLUMN_COUNT = 1048576, 16384
# Marks functions and names newer than the file format.
_NEWER_NAME_PREFIX_PATTERN = re.compile(r"^(?:_xl(?:fn|ws|l|udf|pm|nm)\.)+")
_UNQUOTED_SHEET_NAME_PATTERN = re.compile(r"(?!\d|[A-Za-z]{1,3}\d+$|[Rr]?\d*[Cc]?\d*$)[\w.]+")


class UnreadableFormula(ValueError):
    """A formula with a part this module does not know exactly: no formula is better than a wrong one."""


def readable_defined_name(name):
    """A name or function without the prefix that Excel stores but does not show."""
    return _NEWER_NAME_PREFIX_PATTERN.sub("", name)


def sheet_prefix(first, last=None, book=""):
    """``Sheet1!`` or, for a range of sheets, ``Sheet1:Sheet3!``, with the quotes Excel needs."""
    name = (f"[{book}]" if book else "") + first + (f":{last}" if last and last != first else "")
    if not book and _UNQUOTED_SHEET_NAME_PATTERN.fullmatch(first) and (
            not last or _UNQUOTED_SHEET_NAME_PATTERN.fullmatch(last)):
        return name + "!"
    return "'" + name.replace("'", "''") + "'!"


class _AddressLayout:
    """The size of a sheet in one version of the format, and how many bytes the parts of addresses take."""

    def __init__(self, version):
        self.version = version
        self.row_count, self.column_count = 65536 if version == 8 else 16384, 256
        self.cell_size = 4 if version == 8 else 3
        self.sheet_size = 14 if version in (5, 7) else 2
        self.array_size, self.evaluated_area_size = (7, 6) if version > 2 else (6, 4)

    def read_corners(self, data, position, is_area):
        """(row, column, row is relative, column is relative) of the first and, for an area, the last cell."""
        count = 2 if is_area else 1
        if self.version < 8:  # the flags stand in the upper bits of the row, later in those of the column
            rows = unpack_from(f"<{count}H", data, position)
            columns = unpack_from(f"<{count}B", data, position + 2 * count)
            return [(row & 0x3FFF, column, row >> 15, row >> 14 & 1) for row, column in zip(rows, columns)]
        rows = unpack_from(f"<{count}H", data, position)
        columns = unpack_from(f"<{count}H", data, position + 2 * count)
        return [(row, column & 0x3FFF, column >> 15, column >> 14 & 1) for row, column in zip(rows, columns)]


_LAYOUT_BY_VERSION = {version: _AddressLayout(version) for version in (2, 3, 4, 5, 7, 8)}


def _format_address(layout, corners, base_cell=None):
    """``$A1:B$2`` for one or two corners; ``base_cell`` turns the offsets of a shared formula into cells."""
    if base_cell is not None:
        base_row, base_column = base_cell
        corners = [((row + base_row) % layout.row_count if row_is_relative else row,
                    (column + base_column) % layout.column_count if column_is_relative else column,
                    row_is_relative, column_is_relative)
                   for row, column, row_is_relative, column_is_relative in corners]
    column_names = [("" if column_is_relative else "$") + get_column_letter(column + 1)
                    for _, column, _, column_is_relative in corners]
    row_names = [("" if row_is_relative else "$") + str(row + 1) for row, _, row_is_relative, _ in corners]
    if len(corners) == 1:
        return column_names[0] + row_names[0]
    (top, left, *_), (bottom, right, *_) = corners
    if top == 0 and bottom == layout.row_count - 1:  # whole columns
        return ":".join(column_names)
    if left == 0 and right == layout.column_count - 1:  # whole rows
        return ":".join(row_names)
    return ":".join(column + row for column, row in zip(column_names, row_names))


def _parenthesize(operand, rank):
    """The text of an operand, in parentheses when its own operator binds less strongly than ``rank``."""
    text, own_rank = operand
    return text if own_rank >= rank else f"({text})"


def _format_argument(operand):
    """An argument of a function; a union needs parentheses, as its comma would part two arguments."""
    text, rank = operand
    return f"({text})" if rank == _RANK_UNION else text


def _quote_text(text):
    return '"' + text.replace('"', '""') + '"'


def _read_array_constant(layout, extra, position, read_text):
    """An array constant from the data behind the tokens, and where that data ends."""
    column_count, row_count = unpack_from("<BH", extra, position)
    column_count = column_count + 1 if layout.version == 8 else column_count or 256
    row_count += 1
    position += 3
    if column_count * row_count > 65536:
        raise UnreadableFormula
    rows = []
    for _ in range(row_count):
        values = []
        for _ in range(column_count):
            kind, size = extra[position], 8
            position += 1
            if kind == _ARRAY_NUMBER:
                values.append(number_literal(unpack_from("<d", extra, position)[0]))
            elif kind == _ARRAY_TEXT:
                text, end = read_text(extra, position, 2)
                values.append(_quote_text(text))
                size = end - position
            elif kind == _ARRAY_BOOLEAN:
                values.append("TRUE" if extra[position] else "FALSE")
            elif kind == _ARRAY_ERROR:
                values.append(ERROR_VALUES[extra[position]])
            elif kind == _ARRAY_EMPTY:
                values.append("")
            else:
                raise UnreadableFormula
            position += size
        rows.append(",".join(values))
    return "{" + ";".join(rows) + "}", position


def number_literal(value):
    """A number as it is typed in a formula."""
    return str(int(value)) if value == int(value) and abs(value) < 1e15 else f"{value:.15g}".upper()


def formula_text(tokens, extra, version, book, cell, *, shared=False):
    """The text of a formula without "=".

    ``extra`` is the data behind the tokens, ``book`` names the sheets and names of the workbook, ``cell`` is
    (row, column) from 0. The tokens of a ``shared`` formula hold offsets from that cell.
    Raises UnreadableFormula and never guesses.
    """
    try:
        return _FormulaDecoder(tokens, extra, _LAYOUT_BY_VERSION[version], book, cell if shared else None).decode()
    except (StructError, LookupError, ValueError, OverflowError, TypeError) as exc:
        raise UnreadableFormula from exc


class _FormulaDecoder:
    """Rebuilds the text of one formula from its tokens.

    The tokens stand in the order of the calculation: operands go on a stack, and an operator replaces its
    operands there by its result. Each entry is (text, rank of its last operator).
    """

    def __init__(self, tokens, extra, layout, book, base_cell):
        self.tokens, self.extra, self.layout, self.book = tokens, extra, layout, book
        self.base_cell = base_cell  # for the offsets of a shared formula, else None
        self.version = layout.version
        self.position = self.extra_position = 0
        self.stack = []
        self.white_space = {}  # kind: how much of it was typed in front of the next token

    def decode(self):
        end = len(self.tokens)
        if not 0 < end <= MAX_TOKEN_BYTES:
            raise UnreadableFormula
        while self.position < end:
            code = self.tokens[self.position]
            token = code & 0x1F | 0x20 if code & 0x60 else code
            self.position += 1
            if token in _BINARY_OPERATORS:
                self._apply_binary_operator(token)
            elif token in _REFERENCE_TOKENS:
                self._read_reference(token)
            elif token in _CONSTANT_TOKENS:
                self._push(self._read_constant(token))
            elif token in (_TOKEN_FUNCTION, _TOKEN_VARIABLE_FUNCTION):
                self._read_function_call(token)
            elif token == _TOKEN_ATTRIBUTE:
                self._read_attribute()
            elif token in (_TOKEN_UNARY_PLUS, _TOKEN_UNARY_MINUS, _TOKEN_PERCENT, _TOKEN_PARENTHESES):
                self._change_last_operand(token)
            elif token in _SHEET_REFERENCE_TOKENS and self.version > 4:
                self._read_sheet_reference(token)
            elif token == _TOKEN_NAME:
                self._push(self.book.defined_name(unpack_from("<H", self.tokens, self.position)[0]))
                self.position += {2: 7, 3: 10, 4: 10, 5: 14, 7: 14}.get(self.version, 4)
            elif token == _TOKEN_EXTERNAL_NAME and self.version > 4:
                self._read_external_name()
            elif token in _EVALUATED_AREA_TOKENS:
                self._skip_evaluated_areas(token)
            else:
                raise UnreadableFormula
        if len(self.stack) != 1 or self.position != end:
            raise UnreadableFormula
        text, _ = self.stack[0]
        if len(text) > MAX_FORMULA_LENGTH:
            raise UnreadableFormula
        return text

    def _push(self, text):
        """Put an operand on the stack, with the white space typed in front of it."""
        self.stack.append((self._take_white_space(_BEFORE_TOKEN) + text, _RANK_OPERAND))

    def _take_white_space(self, kinds):
        """The spaces and line breaks of these kinds that were typed in front of the next part."""
        if not self.white_space:
            return ""
        return "".join(("\n" if kind & 1 else " ") * self.white_space.pop(kind, 0) for kind in kinds)

    def _apply_binary_operator(self, token):
        sign, rank = _BINARY_OPERATORS[token]
        right, left = self.stack.pop(), self.stack.pop()
        text = _parenthesize(left, rank) + self._take_white_space(_BEFORE_TOKEN) + sign + _parenthesize(right, rank + 1)
        self.stack.append((text, rank))

    def _change_last_operand(self, token):
        """A sign, a percent sign or typed parentheses."""
        operand = self.stack.pop()
        space = self._take_white_space(_BEFORE_TOKEN)
        if token == _TOKEN_PERCENT:
            self.stack.append((_parenthesize(operand, _RANK_PERCENT) + space + "%", _RANK_PERCENT))
        elif token == _TOKEN_PARENTHESES:
            opening = space + self._take_white_space(_BEFORE_OPENING) + "("
            self.stack.append((opening + operand[0] + self._take_white_space(_BEFORE_CLOSING) + ")", _RANK_OPERAND))
        else:
            sign = "+" if token == _TOKEN_UNARY_PLUS else "-"
            self.stack.append((space + sign + _parenthesize(operand, _RANK_SIGN), _RANK_SIGN))

    def _read_constant(self, token):
        """The text of a value that stands in the formula itself."""
        tokens, position = self.tokens, self.position
        if token == _TOKEN_INTEGER:
            self.position += 2
            return str(unpack_from("<H", tokens, position)[0])
        if token == _TOKEN_NUMBER:
            self.position += 8
            return number_literal(unpack_from("<d", tokens, position)[0])
        if token == _TOKEN_TEXT:
            text, self.position = self.book.read_text(tokens, position, 1)
            return _quote_text(text)
        if token == _TOKEN_BOOLEAN:
            self.position += 1
            return "TRUE" if tokens[position] else "FALSE"
        if token == _TOKEN_ERROR:
            self.position += 1
            return ERROR_VALUES[tokens[position]]
        if token == _TOKEN_ARRAY:
            text, self.extra_position = _read_array_constant(self.layout, self.extra, self.extra_position,
                                                             self.book.read_text)
            self.position += self.layout.array_size
            return text
        return ""  # a missing argument

    def _read_attribute(self):
        """White space, the short form of SUM, or hints for the calculation, which add nothing to the text."""
        flags = self.tokens[self.position]
        data_size = 2 if self.version > 2 else 1
        data = unpack_from("<H" if self.version > 2 else "<B", self.tokens, self.position + 1)[0]
        self.position += 1 + data_size
        if flags & _ATTRIBUTE_CHOOSE:  # a table with the places of the choices follows
            self.position += (data + 1) * data_size
        elif flags & _ATTRIBUTE_SUM:
            argument = _format_argument(self.stack.pop())
            self._push("SUM(" + argument + self._take_white_space(_BEFORE_CLOSING) + ")")
        elif flags & _ATTRIBUTE_SPACE:
            kind, count = data & 0xFF, data >> 8
            self.white_space[kind] = min(self.white_space.get(kind, 0) + count, 255)

    def _read_function_call(self, token):
        """A function with its arguments, which are the last operands on the stack."""
        stack, argument_count = self.stack, None
        if token == _TOKEN_VARIABLE_FUNCTION:
            argument_count = self.tokens[self.position] & 0x7F
            self.position += 1
        number = unpack_from("<H" if self.version > 3 else "<B", self.tokens, self.position)[0]
        self.position += 2 if self.version > 3 else 1
        if number == _CUSTOM_FUNCTION and argument_count:
            name = stack[-argument_count][0]
            argument_count -= 1
        else:
            name, fixed_count = _FUNCTION_BY_NUMBER[number]
            argument_count = fixed_count if argument_count is None else argument_count
        if argument_count is None or argument_count > len(stack):
            raise UnreadableFormula
        first_argument = len(stack) - argument_count
        arguments = ",".join(map(_format_argument, stack[first_argument:]))
        del stack[first_argument - (number == _CUSTOM_FUNCTION):]
        self._push(name + "(" + arguments + self._take_white_space(_BEFORE_CLOSING) + ")")

    def _read_reference(self, token):
        """A cell or an area of the same sheet."""
        is_area = token & 1
        if token in (_TOKEN_DELETED_CELL, _TOKEN_DELETED_AREA):
            self._push("#REF!")
        else:
            corners = self.layout.read_corners(self.tokens, self.position, is_area)
            base_cell = self.base_cell if token in (_TOKEN_RELATIVE_CELL, _TOKEN_RELATIVE_AREA) else None
            self._push(_format_address(self.layout, corners, base_cell))
        self.position += self.layout.cell_size << is_area

    def _read_sheet_reference(self, token):
        """A cell or an area of another sheet or file."""
        is_area = token & 1
        prefix = self.book.read_sheet_prefix(self.tokens, self.position)
        self.position += self.layout.sheet_size
        if token in (_TOKEN_DELETED_SHEET_CELL, _TOKEN_DELETED_SHEET_AREA):
            address = "#REF!"
        else:
            corners = self.layout.read_corners(self.tokens, self.position, is_area)
            address = _format_address(self.layout, corners, self.base_cell)
        self._push(prefix + address)
        self.position += self.layout.cell_size << is_area

    def _read_external_name(self):
        """A name of another file or sheet, or a function of an add-in."""
        is_old = self.version < 8
        sheet = unpack_from("<h" if is_old else "<H", self.tokens, self.position)[0]
        number = unpack_from("<H", self.tokens, self.position + (10 if is_old else 2))[0]
        self._push(self.book.external_name(sheet, number))
        self.position += 24 if is_old else 6

    def _skip_evaluated_areas(self, token):
        """Areas as Excel calculated them last; the tokens that they come from follow."""
        if token in (_TOKEN_STORED_AREAS, _TOKEN_AREAS_ERROR, _TOKEN_AREAS_TOO_LARGE):
            self.position += self.layout.evaluated_area_size
            if token == _TOKEN_STORED_AREAS:  # the areas themselves stand behind the tokens
                count = unpack_from("<H", self.extra, self.extra_position)[0]
                self.extra_position += 2 + count * (8 if self.version == 8 else 6)
        else:
            self.position += 2 if self.version > 2 else 1


# A reference in R1C1 notation. Groups: quoted text or sheet name; row and column of a cell; whole row; whole column.
_R1C1_REFERENCE_PATTERN = re.compile(
    r"""("(?:[^"]|"")*"|'(?:[^']|'')*')|(?<![\w.\\])R(\d+|\[-?\d+\])?C(\d+|\[-?\d+\])?(?![\w(.])"""
    r"""|(?<![\w.\\])(?:R(\d+|\[-?\d+\])|C(\d+|\[-?\d+\]))(?![\w(.\[])""", re.I)


def convert_r1c1_formula(text, row, column):
    """A formula in R1C1 notation, as XML spreadsheets store it, in A1 notation for the cell at (row, column) from 0."""

    def resolve(value, current, limit):
        """(index from 0, "$" when it is fixed) of a row or column: none is the current one, [n] an offset from it."""
        if value is None:
            return current, ""
        if value.startswith("["):
            return (current + int(value[1:-1])) % limit, ""
        return int(value) - 1, "$"

    def convert_reference(match):
        quoted, cell_row, cell_column, whole_row, whole_column = match.groups()
        if quoted:
            return quoted
        if whole_row:
            index, dollar = resolve(whole_row, row, _XLSX_ROW_COUNT)
            return f"{dollar}{index + 1}:{dollar}{index + 1}"
        if whole_column:
            index, dollar = resolve(whole_column, column, _XLSX_COLUMN_COUNT)
            return f"{dollar}{get_column_letter(index + 1)}:{dollar}{get_column_letter(index + 1)}"
        row_index, row_dollar = resolve(cell_row, row, _XLSX_ROW_COUNT)
        column_index, column_dollar = resolve(cell_column, column, _XLSX_COLUMN_COUNT)
        return column_dollar + get_column_letter(column_index + 1) + row_dollar + str(row_index + 1)

    try:
        text = _R1C1_REFERENCE_PATTERN.sub(convert_reference, text)
    except ValueError as exc:
        raise UnreadableFormula from exc
    # R1:R3 became 1:1:3:3 and has to be 1:3.
    return re.sub(r"(\$?[A-Z]+|\$?\d+):\1:(\$?[A-Z]+|\$?\d+):\2(?!\w)", r"\1:\2", text)
