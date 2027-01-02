"""Show a stored cell value in the notation of its Excel number format, such as 0.00 or yyyy-mm-dd.

``format_number`` is for numbers and dates, ``format_text`` for texts. The readers of .xlsx, .xls and .ppt files
use them.
A typed number is never rounded: decimals that its format hides are shown all the same. The result of a
formula is shown as Excel displays it, and so is a result that somebody pasted as a value.
"""
from collections import namedtuple
from datetime import date, timedelta
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation, localcontext
from fractions import Fraction
from functools import lru_cache
import re

SHORT_DATE = "yyyy-mm-dd"
# The codes Excel does not write into a file. 14 and 22 follow the settings of the computer, so they are shown as
# ISO dates.
BUILTIN_NUMBER_FORMATS = {
    1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 5: '"$"#,##0_);("$"#,##0)', 6: '"$"#,##0_);[Red]("$"#,##0)',
    7: '"$"#,##0.00_);("$"#,##0.00)', 8: '"$"#,##0.00_);[Red]("$"#,##0.00)', 9: "0%", 10: "0.00%", 11: "0.00E+00",
    12: "# ?/?", 13: "# ??/??", 14: SHORT_DATE, 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: SHORT_DATE + " h:mm", 37: "#,##0_);(#,##0)",
    38: "#,##0_);[Red](#,##0)", 39: "#,##0.00_);(#,##0.00)", 40: "#,##0.00_);[Red](#,##0.00)",
    41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', 42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
    45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss.0", 48: "##0.0E+0", 49: "@",
    **dict.fromkeys((*range(27, 32), 36, *range(50, 59)), SHORT_DATE), **dict.fromkeys(range(32, 36), "h:mm:ss"),
}
# How libraries spell 14 and 22 when they write the code out.
_DIGITS_OF_A_RESULT = 12  # nobody types so many digits for a number with decimals
_SYSTEM_DATE_FORMATS = {"mm-dd-yy": SHORT_DATE, "m/d/yy": SHORT_DATE, "m/d/yy h:mm": SHORT_DATE + " h:mm"}
_ENGLISH_NAMES = (
    ("January", "February", "March", "April", "May", "June",
     "July", "August", "September", "October", "November", "December"),
    ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"))
_INDONESIAN_NAMES = (
    ("Januari", "Februari", "Maret", "April", "Mei", "Juni",
     "Juli", "Agustus", "September", "Oktober", "November", "Desember"),
    ("Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"))
# The parts of a format code, in the order of the groups: "quoted text", \escaped character, [condition, colour or
# locale], _ (a space as wide as the next character), * (fills the cell with the next character), General, AM/PM,
# exponent, date letters, semicolon, any other character.
_FORMAT_TOKEN_PATTERN = re.compile(r'"([^"]*)"?|\\(.)|\[([^\]]*)\]|_(.)|\*(.)|(General)|(AM/PM|A/P|上午/下午)|(E[+-])'
                    r"|(y+|m+|d+|h+|s+(?:\.0+)?|b+|e+|g+)|(;)|(.)", re.I | re.S)
_CONDITION_PATTERN = re.compile(r"(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)$")
DATE_SERIAL_LIMIT = 2958466  # the first day number without a date: Excel knows no date after 9999-12-31
# One part of a format code. kind: "date", "number", "general", "text", "literal" or "empty"; tokens: (kind, text)
# pairs; condition: (comparison, Decimal) or None; calendar_names: the names of the months and of the weekdays.
_Section = namedtuple("_Section", "kind tokens condition calendar_names colour")


@lru_cache(4096)
def _parse_sections(code):
    """The sections of a format code, which are separated by semicolons: four at most."""
    code = _SYSTEM_DATE_FORMATS.get(code.lower(), code)[:1000]
    sections, tokens, condition, calendar_names, colour = [], [], None, _ENGLISH_NAMES, ""
    for match in _FORMAT_TOKEN_PATTERN.finditer(code):
        quoted, escaped, bracket, space, fill, general, am_pm, exponent, date_part, separator, char = match.groups()
        if separator:
            sections.append(_build_section(tokens, condition, calendar_names, colour))
            tokens, condition, calendar_names, colour = [], None, _ENGLISH_NAMES, ""
        elif bracket is not None:
            condition_match = _CONDITION_PATTERN.match(bracket)
            if bracket.startswith("$"):  # [$currency-locale]
                symbol, _, locale = bracket[1:].partition("-")
                if symbol:
                    tokens.append(("literal", symbol))
                if re.fullmatch(r"(?:\w*0)?421|id(?:-ID)?", locale, re.I):
                    calendar_names = _INDONESIAN_NAMES
            elif condition_match:
                condition = condition_match[1], Decimal(condition_match[2])
            elif re.fullmatch("h+|m+|s+", bracket, re.I):
                tokens.append(("elapsed", bracket.lower()))
            else:
                colour = bracket.lower()
        elif general:
            tokens.append(("general", ""))
        elif am_pm:
            tokens.append(("am_pm", am_pm))
        elif exponent:
            tokens.append(("exponent", exponent[1]))
        elif date_part:
            tokens.append(("date", date_part.lower()))
        elif char and char in "0#?":
            tokens.append(("digit", char))
        elif char and char in ".,%/@":
            tokens.append((char, char))
        else:
            literal = next((text for text in (quoted, escaped, char) if text is not None), None)
            if literal is None:
                literal = " " if space or fill == " " else ""
            tokens.append(("literal", literal))
    sections.append(_build_section(tokens, condition, calendar_names, colour))
    return sections[:4]


def _build_section(tokens, condition, calendar_names, colour):
    """A finished section; the kinds of its tokens decide what it can show."""
    token_kinds = {kind for kind, _ in tokens}
    if token_kinds & {"date", "elapsed"}:
        section_kind = "date"
    elif "digit" in token_kinds:
        section_kind = "number"
    elif "general" in token_kinds:
        section_kind = "general"
    elif "@" in token_kinds:
        section_kind = "text"
    else:
        section_kind = "literal" if tokens else "empty"
    if section_kind == "date":
        tokens = _mark_minutes(tokens)
    else:  # outside dates the letters of AM/PM stand for themselves
        tokens = tuple(("literal", text) if kind == "am_pm" else (kind, text) for kind, text in tokens)
    return _Section(section_kind, tokens, condition, calendar_names, colour)


def _mark_minutes(tokens):
    """The tokens of a date with "n" for minutes: "m" means minutes after hours and before seconds, else the month."""
    tokens = [("literal", text) if kind in {"digit", ".", ",", "%", "/", "exponent"} else (kind, text)
              for kind, text in tokens]
    date_indexes = [index for index, (kind, _) in enumerate(tokens) if kind in {"date", "elapsed"}]
    for position, index in enumerate(date_indexes):
        kind, text = tokens[index]
        if kind != "date" or text not in {"m", "mm"}:
            continue
        follows_hours = position and tokens[date_indexes[position - 1]][1][0] == "h"
        if follows_hours or position + 1 < len(date_indexes) and tokens[date_indexes[position + 1]][1][0] == "s":
            tokens[index] = "date", "n" * len(text)
    return tuple(tokens)


def _choose_section(sections, value):
    """(section for this number, whether the section itself says that the number is negative)."""
    comparisons = {"<": value.__lt__, ">": value.__gt__, "<=": value.__le__, ">=": value.__ge__,
                   "=": value.__eq__, "<>": value.__ne__}
    number_sections = [section for section in sections if section.kind != "text"] or sections
    number_sections = number_sections[:3]
    if any(section.condition for section in number_sections):
        for section in number_sections:
            if section.condition is None:
                return section, False
            comparison, limit = section.condition
            if comparisons[comparison](limit):
                return section, comparison in {"<", "<="} and limit <= 0
        return number_sections[-1], False
    if value < 0 and len(number_sections) > 1:
        return number_sections[1], True
    return number_sections[2 if value == 0 and len(number_sections) > 2 else 0], False


def _differs_only_in_colour(sections, section):
    """Whether nothing but its colour tells a negative number from a positive one, as in 0.00;[Red]0.00."""
    if len(sections) < 2:
        return False
    other_section = sections[section is sections[0]]
    own_literals, other_literals = ({text.strip() for kind, text in each.tokens if kind == "literal"}
                                    for each in (section, other_section))
    return section.colour != other_section.colour and own_literals <= other_literals | {""}


def _format_plain(value):
    """A decimal without an exponent or trailing zeros."""
    text = format(value, "f")
    return text.rstrip("0").rstrip(".") if "." in text else text


def _format_general(value, typed_text):
    """General: what was typed, or a result in the eleven characters Excel has for it."""
    if typed_text is not None:
        return typed_text
    if value == value.to_integral_value() and abs(value) < 10 ** 15:
        return _format_plain(value)  # Excel would write 1.23457E+11 and lose digits
    magnitude = value.adjusted()
    if -5 < magnitude < 11:
        return _format_plain(value.quantize(Decimal(1).scaleb(-max(0, 9 - max(magnitude, 0))), ROUND_HALF_UP))
    mantissa, _, exponent = format(value, ".5E").partition("E")
    return f"{_format_plain(Decimal(mantissa))}E{exponent[0]}{exponent[1:].zfill(2)}"


def _count_decimals(value):
    """How many digits a decimal has behind its point, without trailing zeros."""
    return max(0, -value.normalize().as_tuple().exponent)


@lru_cache(4096)
def _parse_simple_format(tokens):
    """The parts of a code such as #,##0.00, which most cells have; None for any other code.

    (text before, format specification of Python, count of decimals, text after, count of percent signs)
    """
    kind_codes = "".join({"digit": text, "literal": "L"}.get(kind, kind if len(kind) == 1 else "X")
                         for kind, text in tokens)
    match = re.fullmatch(r"(L*)(#,##0|#*0)((?:\.0+)?)([L%]*)", kind_codes)
    if match is None:
        return None
    texts = [text for _, text in tokens]
    return ("".join(texts[:match.end(1)]), ",f" if "," in match[2] else "f", max(0, len(match[3]) - 1),
            "".join(texts[match.start(4):]), match[4].count("%"))


def _format_digits(tokens, value, typed):
    """The digits of a positive number laid out over the placeholders of its format."""
    if (simple_format := _parse_simple_format(tokens)) is not None:
        before, specification, decimal_count, after, percent_count = simple_format
        value = value.scaleb(2 * percent_count) if percent_count else value
        decimal_count = max(decimal_count, _count_decimals(value)) if typed else decimal_count
        return before + format(value.quantize(Decimal(1).scaleb(-decimal_count), ROUND_HALF_UP), specification) + after
    kinds = [kind for kind, _ in tokens]
    if "/" in kinds and "digit" in kinds[:kinds.index("/")]:
        return _format_fraction(tokens, kinds.index("/"), value, typed)
    value = value.scaleb(2 * kinds.count("%"))

    exponent_index = kinds.index("exponent") if "exponent" in kinds else len(kinds)
    point_index = kinds.index(".") if "." in kinds[:exponent_index] else exponent_index
    whole_places = [index for index in range(point_index) if kinds[index] == "digit"]
    decimal_places = [index for index in range(point_index, exponent_index) if kinds[index] == "digit"]
    comma_indexes = [index for index in range(exponent_index) if kinds[index] == ","]
    last_place = max(whole_places + decimal_places, default=0)
    is_grouped = bool(whole_places) and any(whole_places[0] < index < whole_places[-1] for index in comma_indexes)
    # Each comma behind the digits divides the number by a thousand.
    value = value.scaleb(-3 * sum(index > (whole_places[-1] if whole_places and index < point_index else last_place)
                                  for index in comma_indexes))
    exponent = 0
    if exponent_index < len(kinds):
        exponent = _find_exponent(value, len(whole_places), len(decimal_places))
        value = value.scaleb(-exponent)

    decimal_count = max(len(decimal_places), _count_decimals(value)) if typed else len(decimal_places)
    rounded = value.quantize(Decimal(1).scaleb(-decimal_count), ROUND_HALF_UP)
    digits, _, decimals = format(rounded, "f").partition(".")
    digits = "" if digits == "0" else digits
    text_by_token = _fill_whole_places(tokens, whole_places, digits, is_grouped)
    if not whole_places and digits:
        text_by_token[point_index] = digits + "."
    decimal_texts, more_decimals = _fill_decimal_places(tokens, decimal_places, decimals)
    text_by_token.update(decimal_texts)
    if more_decimals and decimal_places:
        text_by_token[decimal_places[-1]] += more_decimals
    elif more_decimals and point_index < exponent_index:
        text_by_token[point_index] = text_by_token.get(point_index, ".") + more_decimals
    elif more_decimals:
        last_whole_place = max(whole_places, default=0)
        text_by_token[last_whole_place] = text_by_token.get(last_whole_place, "") + "." + more_decimals

    parts = []
    for index, (kind, literal) in enumerate(tokens):
        if index in text_by_token:
            parts.append(text_by_token[index])
        elif kind == "exponent":
            sign = "-" if exponent < 0 else "+" if literal == "+" else ""
            parts.append("E" + sign + str(abs(exponent)).zfill(kinds[index:].count("digit")))
        elif kind not in {",", "digit"}:
            parts.append(literal)
    return "".join(parts)


def _find_exponent(value, whole_count, decimal_count):
    """The power of ten behind the "E"; with several places before the point it is a multiple of their count."""
    if not value:
        return 0
    step = max(1, whole_count)
    exponent = value.adjusted() // step * step
    if step == 1 and value.scaleb(-exponent).quantize(Decimal(1).scaleb(-decimal_count), ROUND_HALF_UP) >= 10:
        exponent += 1  # 9.99 is rounded to 10.0
    return exponent


def _fill_whole_places(tokens, places, digits, is_grouped):
    """{token index: text} for the placeholders before the point; the first one takes all digits that are left."""
    text_by_token = {}
    for position, index in enumerate(reversed(places)):
        if position >= len(digits):
            text = {"0": "0", "?": " "}.get(tokens[index][1], "")
        elif position == len(places) - 1:
            text = digits[:len(digits) - position]
        else:
            text = digits[len(digits) - position - 1]
        if is_grouped and text.strip():
            grouped = ""
            for offset, digit in enumerate(text):
                digits_after = position + len(text) - offset - 1
                grouped += digit + ("," if digits_after and digits_after % 3 == 0 else "")
            text = grouped
        text_by_token[index] = text
    return text_by_token


def _fill_decimal_places(tokens, places, decimals):
    """({token index: text} for the placeholders behind the point, the decimals that have no placeholder)."""
    kept = len(decimals)
    while kept and decimals[kept - 1] == "0" and (kept > len(places) or tokens[places[kept - 1]][1] != "0"):
        kept -= 1
    text_by_token = {}
    for position, index in enumerate(places):
        if position < kept:
            text_by_token[index] = decimals[position]
        else:
            text_by_token[index] = " " if tokens[index][1] == "?" else ""
    return text_by_token, decimals[len(places):kept]


def _format_fraction(tokens, slash_index, value, typed):
    """A positive number as a fraction such as 1 1/2; a typed one in decimals when the fraction is not exact."""
    start = slash_index
    while start and tokens[start - 1][0] == "digit":
        start -= 1
    end = slash_index + 1
    while end < len(tokens) and (tokens[end][0] == "digit"
                                 or tokens[end][0] == "literal" and tokens[end][1].isdigit()):
        end += 1
    denominator_code = "".join(text for _, text in tokens[slash_index + 1:end])
    has_whole_part = any(kind == "digit" for kind, _ in tokens[:start])
    exact_value = Fraction(value)
    if re.search("[1-9]", denominator_code):  # a fixed denominator, as in # ?/8
        denominator = min(int(re.sub("[#?]", "0", denominator_code)), 10 ** 6) or 1
        numerator = int(exact_value * denominator + Fraction(1, 2))
        fraction = Fraction(numerator, denominator)
    else:
        fraction = exact_value.limit_denominator(10 ** min(max(len(denominator_code), 1), 6) - 1)
        numerator, denominator = fraction.numerator, fraction.denominator
    if typed and abs(fraction - exact_value) > Fraction(1, 10 ** 12):
        return _format_plain(value)
    whole_number = 0
    if has_whole_part:
        whole_number, numerator = divmod(numerator, denominator)
    shown = []
    if whole_number or has_whole_part and not numerator:
        shown.append(str(whole_number))
    if numerator or not has_whole_part:
        shown.append(f"{numerator}/{denominator}")
    first_digit_index = next((index for index, (kind, _) in enumerate(tokens) if kind == "digit"), start)
    text_before = "".join(text for _, text in tokens[:first_digit_index])
    text_after = "".join(text for kind, text in tokens[end:] if kind != "digit")
    return text_before + " ".join(shown) + text_after


def _find_calendar_day(serial, date1904):
    """(year, month, day, weekday) of a day number, with the two days that only the calendar of Excel has."""
    if date1904:
        day = date(1904, 1, 1) + timedelta(serial)
    elif serial == 0:
        return 1900, 1, 0, 5
    elif serial == 60:
        return 1900, 2, 29, 2
    else:
        day = date(1899, 12, 31 if serial < 60 else 30) + timedelta(serial)
    return day.year, day.month, day.day, day.weekday() if serial > 60 or date1904 else (day.weekday() - 1) % 7


def _format_date(section, value, typed, date1904):
    """A number of days as a date or time; None when the calendar of Excel does not have it."""
    if value < 0 or value >= DATE_SERIAL_LIMIT - (1462 if date1904 else 0):
        return None
    second_decimals = min(6, max((len(text) - text.index(".") - 1 for kind, text in section.tokens
                                  if kind == "date" and "." in text), default=0))
    ticks_per_second = 10 ** second_decimals
    ticks = int((value * 86400 * ticks_per_second).to_integral_value(ROUND_HALF_UP))
    total_seconds, second_fraction = divmod(ticks, ticks_per_second)
    year, month, day, weekday = _find_calendar_day(total_seconds // 86400, date1904)
    second_of_day = total_seconds % 86400
    hour, minute, second = second_of_day // 3600, second_of_day // 60 % 60, second_of_day % 60
    month_names, day_names = section.calendar_names
    has_am_pm = any(kind == "am_pm" for kind, _ in section.tokens)
    parts, shown_letters = [], set()  # the letters of d, m, y, h, n (minutes), s and e that the text tells
    for kind, code in section.tokens:
        letter, width = code[:1], len(code)
        if kind == "elapsed":
            shown_letters.update({"h": "dh", "m": "dhn", "s": "dhns"}[letter])
            parts.append(str(total_seconds // {"h": 3600, "m": 60, "s": 1}[letter]).zfill(width))
        elif kind == "am_pm":
            parts.append((code.upper() if width > 3 else code).split("/")[hour >= 12])
        elif kind != "date":
            parts.append(code)
        else:
            shown_letters.add(letter)
            if letter == "m":
                name = month_names[month - 1]
                parts.append(str(month).zfill(width) if width < 3 else
                             name[:3] if width == 3 else name[:1] if width == 5 else name)
            elif letter == "d":
                name = day_names[weekday]
                parts.append(str(day).zfill(width) if width < 3 else name[:3] if width == 3 else name)
                if width > 2:
                    shown_letters.discard("d")
            elif letter in "ye":
                parts.append(str(year % 100).zfill(2) if width < 3 and letter == "y" else str(year))
            elif letter == "b":  # the Buddhist calendar
                parts.append(str(year + 543))
            elif letter == "h":
                parts.append(str((hour % 12 or 12) if has_am_pm else hour).zfill(width))
            elif letter == "n":
                parts.append(str(minute).zfill(width))
            elif letter == "s":
                parts.append(str(second).zfill(len(code.partition(".")[0])))
                if "." in code:
                    parts.append("." + str(second_fraction).zfill(second_decimals))
    text = " ".join("".join(parts).split())
    if not typed:
        return text
    return _add_hidden_parts(text, shown_letters, (year, month, day), (hour, minute, second), total_seconds)


def _add_hidden_parts(text, shown_letters, year_month_day, hour_minute_second, total_seconds):
    """A typed date or time with what its format hides; nobody hides the first of a month or midnight on purpose."""
    year, month, day = year_month_day
    hour, minute, second = hour_minute_second
    has_time = total_seconds % 86400 != 0
    date_text = f"{year}-{month:02}-{day:02}"
    time_text = f"{hour:02}:{minute:02}" + (f":{second:02}" if second else "")
    if not shown_letters & set("hns"):
        if "d" not in shown_letters and day > 1 and shown_letters & set("mye"):
            return f"{text} ({date_text}{' ' + time_text if has_time else ''})"
        return f"{text} {time_text}" if has_time else text
    if total_seconds >= 86400 and not shown_letters & set("dmye"):
        return f"{text} ({date_text})"
    if second and "s" not in shown_letters or minute and "n" not in shown_letters and "s" not in shown_letters:
        return f"{text} ({time_text})"
    return text


def format_number(raw, number_format, typed=True, date1904=False):
    """What Excel shows for a stored number, which comes as its text in the file; other texts come back as they are."""
    raw = str(raw).strip()
    try:
        value = float(raw)
        if value - value:  # infinite or not a number
            return raw
    except ValueError:
        return raw
    if len(raw) > 40:  # nobody typed it, and the patterns below take ever longer
        raw = format(value, ".15G")
    # Excel keeps 15 significant digits. Digits 16 and 17 of a fraction are binary noise such as
    # 0.23019999999999999; any other length was written on purpose and stays as it is.
    digits_match = re.fullmatch(r"-?0*\.?0*(\d+\.?\d*)", raw)
    has_binary_noise = digits_match is None or "." in raw and len(digits_match[1].replace(".", "")) in (16, 17)
    text = format(value, ".15G") if has_binary_noise or raw.endswith(".0") or not typed else raw
    # A calculation pasted as a value leaves 0.0090000000000000097, which nobody typed; Excel shows 0.009.
    has_more_than_15_digits = len(re.sub("E.*|[-.]", "", raw).strip("0")) > 15
    if has_more_than_15_digits and len(shortened := format(value, ".13G")) < 12 and "E" not in shortened:
        text = shortened
    significant_digits = re.sub(r"E.*|\D", "", text).lstrip("0")
    is_pasted_result = "." in text and len(significant_digits) >= _DIGITS_OF_A_RESULT
    keeps_decimals = typed and not is_pasted_result
    code = str(number_format or "General")
    with localcontext() as context:
        context.prec = 400  # a double has at most 309 digits before the point
        value = Decimal(text)
        # General has eleven characters, too few for a large number.
        typed_text = text if keeps_decimals or typed and abs(value) >= 10 ** 9 else None
        if code == "General":
            return _format_general(value, typed_text)
        sections = _parse_sections(code)
        section, shows_negative = _choose_section(sections, value)
        # A minus sign takes the place of the colour, which Markdown does not show.
        needs_minus = value < 0 and (not shows_negative or _differs_only_in_colour(sections, section))
        absolute_value = abs(value)
        if section.kind == "date":
            shown = _format_date(section, value, typed, date1904)
            return _format_general(value, typed_text) if shown is None else shown
        if section.kind == "empty":
            return ""
        if section.kind == "literal":
            shown = " ".join("".join(literal for _, literal in section.tokens).split())
            return f"{shown} ({text})" if typed and value and shown else shown
        if section.kind in {"general", "text"}:
            number_text = _format_general(absolute_value, typed_text and typed_text.lstrip("-"))
            shown = "".join(number_text if kind in {"general", "@"} else literal for kind, literal in section.tokens)
        else:
            try:
                shown = _format_digits(section.tokens, absolute_value, keeps_decimals)
            except (InvalidOperation, OverflowError):
                shown = _format_general(absolute_value, typed_text and typed_text.lstrip("-"))
    return ("-" if needs_minus else "") + " ".join(shown.split())


def format_text(value, number_format):
    """A text as the text section of its format shows it: "No. "@ puts words around it, ;;; hides it."""
    if number_format in {"General", "@"} or ";" not in number_format and "@" not in number_format:
        return value
    sections = _parse_sections(number_format)
    fourth_section = sections[3] if len(sections) == 4 else None
    section = next((section for section in sections if section.kind == "text"), fourth_section)
    if section is None:
        return value
    return "".join(value if kind == "@" else literal for kind, literal in section.tokens).strip(" ")
