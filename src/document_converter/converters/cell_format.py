"""What a cell shows: a stored number in the notation of its Excel format code.

A typed number is never rounded: decimals its format hides are shown all the same. The result of a
formula is shown as Excel displays it.
"""
from collections import namedtuple
from datetime import date, timedelta
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation, localcontext
from fractions import Fraction
from functools import lru_cache
import re

SHORT_DATE = "yyyy-mm-dd"
# The codes Excel does not write into a file. 14 and 22 follow the settings of the computer, so they are shown the ISO way.
BUILTIN = {
    1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 5: '"$"#,##0_);("$"#,##0)', 6: '"$"#,##0_);[Red]("$"#,##0)',
    7: '"$"#,##0.00_);("$"#,##0.00)', 8: '"$"#,##0.00_);[Red]("$"#,##0.00)', 9: "0%", 10: "0.00%", 11: "0.00E+00",
    12: "# ?/?", 13: "# ??/??", 14: SHORT_DATE, 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: SHORT_DATE + " h:mm", 37: "#,##0_);(#,##0)",
    38: "#,##0_);[Red](#,##0)", 39: "#,##0.00_);(#,##0.00)", 40: "#,##0.00_);[Red](#,##0.00)",
    41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', 42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', 44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
    45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss.0", 48: "##0.0E+0", 49: "@",
    **dict.fromkeys((*range(27, 32), 36, *range(50, 59)), SHORT_DATE), **dict.fromkeys(range(32, 36), "h:mm:ss"),
}
# How libraries spell 14 and 22 when they write the code out.
_SYSTEM = {"mm-dd-yy": SHORT_DATE, "m/d/yy": SHORT_DATE, "m/d/yy h:mm": SHORT_DATE + " h:mm"}
_ENGLISH = (("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"),
            ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"))
_INDONESIAN = (("Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"),
               ("Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"))
_TOKEN = re.compile(r'"([^"]*)"?|\\(.)|\[([^\]]*)\]|_(.)|\*(.)|(General)|(AM/PM|A/P)|(E[+-])'
                    r"|(y+|m+|d+|h+|s+(?:\.0+)?|b+|e+|g+)|(;)|(.)", re.I | re.S)
_CONDITION = re.compile(r"(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)$")
_LAST_DAY = 2958466  # Excel knows no date after 9999-12-31
_Section = namedtuple("_Section", "kind tokens condition names colour")


@lru_cache(4096)
def _sections(code):
    """The parts between the semicolons as (kind, tokens, condition, names of months and days)."""
    code = _SYSTEM.get(code.lower(), code)[:1000]
    sections, tokens, condition, names, colour = [], [], None, _ENGLISH, ""

    def close():
        kinds = {kind for kind, _ in tokens}
        kind = ("date" if kinds & {"date", "elapsed"} else "number" if "digit" in kinds else
                "general" if "general" in kinds else "text" if "@" in kinds else "literal" if tokens else "empty")
        if kind != "date":  # outside dates these letters stand for themselves
            tokens[:] = [("literal", text) if kind == "half" else (kind, text) for kind, text in tokens]
        sections.append(_Section(kind, _minutes(tokens) if kind == "date" else tuple(tokens), condition, names, colour))

    for match in _TOKEN.finditer(code):
        quoted, escaped, bracket, space, fill, general, half, exponent, moment, end, char = match.groups()
        if end:
            close()
            tokens, condition, names, colour = [], None, _ENGLISH, ""
        elif bracket is not None:
            found = _CONDITION.match(bracket)
            if bracket.startswith("$"):
                symbol, _, locale = bracket[1:].partition("-")
                tokens += [("literal", symbol)] if symbol else []
                if re.fullmatch(r"(?:\w*0)?421|id(?:-ID)?", locale, re.I):
                    names = _INDONESIAN
            elif found:
                condition = found[1], Decimal(found[2])
            elif re.fullmatch("h+|m+|s+", bracket, re.I):
                tokens.append(("elapsed", bracket.lower()))
            else:
                colour = bracket.lower()
        elif general:
            tokens.append(("general", ""))
        elif half:
            tokens.append(("half", half))
        elif exponent:
            tokens.append(("exponent", exponent[1]))
        elif moment:
            tokens.append(("date", moment.lower()))
        elif char and char in "0#?":
            tokens.append(("digit", char))
        elif char and char in ".,%/@":
            tokens.append((char, char))
        else:
            literal = next((text for text in (quoted, escaped, char) if text is not None), None)
            tokens.append(("literal", literal if literal is not None else " " if space or fill == " " else ""))
    close()
    return sections[:4]


def _minutes(tokens):
    """In a date "m" means minutes after hours and before seconds."""
    tokens = [("literal", text) if kind in {"digit", ".", ",", "%", "/", "exponent"} else (kind, text) for kind, text in tokens]
    parts = [index for index, (kind, _) in enumerate(tokens) if kind in {"date", "elapsed"}]
    for place, index in enumerate(parts):
        kind, text = tokens[index]
        if kind == "date" and text in {"m", "mm"} and (
                place and tokens[parts[place - 1]][1][0] == "h"
                or place + 1 < len(parts) and tokens[parts[place + 1]][1][0] == "s"):
            tokens[index] = "date", "n" * len(text)
    return tuple(tokens)


def _choose(sections, value):
    """The section for this number, and whether it says itself that the number is negative."""
    tests = {"<": value.__lt__, ">": value.__gt__, "<=": value.__le__, ">=": value.__ge__, "=": value.__eq__, "<>": value.__ne__}
    numeric = [section for section in sections if section.kind != "text"] or sections
    numeric = numeric[:3]
    if any(section.condition for section in numeric):
        for section in numeric:
            if section.condition is None or tests[section.condition[0]](section.condition[1]):
                only_negative = section.condition is not None and section.condition[0] in {"<", "<="} and section.condition[1] <= 0
                return section, only_negative
        return numeric[-1], False
    if value < 0 and len(numeric) > 1:
        return numeric[1], True
    return numeric[2 if value == 0 and len(numeric) > 2 else 0], False


def _only_coloured(sections, section):
    """Whether nothing but its colour tells a negative number from a positive one, as in 0.00;[Red]0.00."""
    if len(sections) < 2:
        return False
    other = sections[section is sections[0]]
    own, common = ({text.strip() for kind, text in part.tokens if kind == "literal"} for part in (section, other))
    return section.colour != other.colour and own <= common | {""}


def _plain(value):
    """A decimal without an exponent or trailing zeros."""
    text = format(value, "f")
    return text.rstrip("0").rstrip(".") if "." in text else text


def _general(value, typed_text):
    """General: what was typed, or a result in the eleven characters Excel has for it."""
    if typed_text is not None:
        return typed_text
    if value == value.to_integral_value() and abs(value) < 10 ** 15:
        return _plain(value)  # Excel would write 1.23457E+11 and lose digits
    size = value.adjusted()
    if -5 < size < 11:
        return _plain(value.quantize(Decimal(1).scaleb(-max(0, 9 - max(size, 0))), ROUND_HALF_UP))
    mantissa, _, exponent = format(value, ".5E").partition("E")
    return f"{_plain(Decimal(mantissa))}E{exponent[0]}{exponent[1:].zfill(2)}"


def _decimals(value):
    return max(0, -value.normalize().as_tuple().exponent)


@lru_cache(4096)
def _common(tokens):
    """(text before, spelling, decimals, text after, percent signs) of codes such as #,##0.00, which most cells have; else None."""
    codes = "".join({"digit": text, "literal": "L"}.get(kind, kind if len(kind) == 1 else "X") for kind, text in tokens)
    match = re.fullmatch(r"(L*)(#,##0|#*0)((?:\.0+)?)([L%]*)", codes)
    if match is None:
        return None
    texts = [text for _, text in tokens]
    return ("".join(texts[:match.end(1)]), ",f" if "," in match[2] else "f", max(0, len(match[3]) - 1),
            "".join(texts[match.start(4):]), match[4].count("%"))


def _number(tokens, value, typed):
    """Lay the digits of a positive number out over the placeholders."""
    if (common := _common(tokens)) is not None:
        before, spelling, places, after, percent = common
        value = value.scaleb(2 * percent) if percent else value
        count = max(places, _decimals(value)) if typed else places
        return before + format(value.quantize(Decimal(1).scaleb(-count), ROUND_HALF_UP), spelling) + after
    kinds = [kind for kind, _ in tokens]
    if "/" in kinds and "digit" in kinds[:kinds.index("/")]:
        return _fraction(tokens, kinds.index("/"), value, typed)
    value = value.scaleb(2 * kinds.count("%"))
    end = kinds.index("exponent") if "exponent" in kinds else len(kinds)
    point = kinds.index(".") if "." in kinds[:end] else end
    whole = [index for index in range(point) if kinds[index] == "digit"]
    places = [index for index in range(point, end) if kinds[index] == "digit"]
    commas = [index for index in range(end) if kinds[index] == ","]
    last = max(whole + places, default=0)
    grouped = bool(whole) and any(whole[0] < index < whole[-1] for index in commas)
    value = value.scaleb(-3 * sum(index > (whole[-1] if whole and index < point else last) for index in commas))
    exponent = 0
    if end < len(kinds):
        step = max(1, len(whole))
        exponent = value.adjusted() - (step - 1) if value else 0
        if step > 1 and value:
            exponent = value.adjusted() // step * step
        rounded = value.scaleb(-exponent).quantize(Decimal(1).scaleb(-len(places)), ROUND_HALF_UP)
        if step == 1 and rounded >= 10:
            exponent += 1
        value = value.scaleb(-exponent)
    count = max(len(places), _decimals(value)) if typed else len(places)
    digits, _, decimals = format(value.quantize(Decimal(1).scaleb(-count), ROUND_HALF_UP), "f").partition(".")
    digits = "" if digits == "0" else digits
    output = {}
    for position, index in enumerate(reversed(whole)):
        take = digits[:len(digits) - position] if position == len(whole) - 1 else digits[len(digits) - position - 1:len(digits) - position or None]
        if position >= len(digits):
            take = {"0": "0", "?": " "}.get(tokens[index][1], "")
        if grouped:
            total = position + len(take)
            take = "".join(digit + ("," if (total - offset - 1) % 3 == 0 and total - offset - 1 else "")
                           for offset, digit in enumerate(take)) if take.strip() else take
        output[index] = take
    if not whole and digits:
        output[point] = digits + "."
    kept = len(decimals)
    while kept and decimals[kept - 1] == "0" and (kept > len(places) or tokens[places[kept - 1]][1] != "0"):
        kept -= 1
    for position, index in enumerate(places):
        output[index] = decimals[position:position + 1] if position < kept else {"?": " "}.get(tokens[index][1], "")
    extra = decimals[len(places):kept]
    if extra and places:
        output[places[-1]] += extra
    elif extra and point < end:
        output[point] = output.get(point, ".") + extra
    elif extra:
        output[max(whole, default=0)] = output.get(max(whole, default=0), "") + "." + extra
    text = []
    for index, (kind, literal) in enumerate(tokens):
        if index in output:
            text.append(output[index])
        elif kind == "exponent":
            size = str(abs(exponent)).zfill(kinds[index:].count("digit"))
            text.append("E" + ("-" if exponent < 0 else "+" if literal == "+" else "") + size)
        elif kind not in {",", "digit"}:
            text.append(literal)
    return "".join(text)


def _fraction(tokens, slash, value, typed):
    first = slash
    while first and tokens[first - 1][0] == "digit":
        first -= 1
    last = slash + 1
    while last < len(tokens) and (tokens[last][0] == "digit" or tokens[last][0] == "literal" and tokens[last][1].isdigit()):
        last += 1
    below = "".join(text for _, text in tokens[slash + 1:last])
    mixed = any(kind == "digit" for kind, _ in tokens[:first])
    exact = Fraction(value)
    if re.search("[1-9]", below):
        bottom = min(int(re.sub("[#?]", "0", below)), 10 ** 6) or 1
        top = int(exact * bottom + Fraction(1, 2))
        found = Fraction(top, bottom)
    else:
        found = exact.limit_denominator(10 ** min(max(len(below), 1), 6) - 1)
        top, bottom = found.numerator, found.denominator
    if typed and abs(found - exact) > Fraction(1, 10 ** 12):
        return _plain(value)
    whole = 0
    if mixed:
        whole, top = divmod(top, bottom)
    shown = " ".join(([str(whole)] if whole or mixed and not top else []) + ([f"{top}/{bottom}"] if top or not mixed else []))
    before = next((index for index, (kind, _) in enumerate(tokens) if kind == "digit"), first)
    return "".join(text for _, text in tokens[:before]) + shown + "".join(text for kind, text in tokens[last:] if kind != "digit")


def _day(serial, date1904):
    """(year, month, day, weekday), with the two days Excel's calendar has and the real one lacks."""
    if date1904:
        found = date(1904, 1, 1) + timedelta(serial)
    elif serial == 0:
        return 1900, 1, 0, 5
    elif serial == 60:
        return 1900, 2, 29, 2
    else:
        found = date(1899, 12, 31 if serial < 60 else 30) + timedelta(serial)
    return found.year, found.month, found.day, found.weekday() if serial > 60 or date1904 else (found.weekday() - 1) % 7


def _moment(section, value, typed, date1904):
    """A serial number as a date or time; None when it is none."""
    if value < 0 or value >= _LAST_DAY - (1462 if date1904 else 0):
        return None
    fine = max((len(text) - text.index(".") - 1 for kind, text in section.tokens if kind == "date" and "." in text), default=0)
    unit = 10 ** min(fine, 6)
    ticks = int((value * 86400 * unit).to_integral_value(ROUND_HALF_UP))
    seconds, rest = divmod(ticks, unit)
    year, month, day, weekday = _day(seconds // 86400, date1904)
    clock = seconds % 86400
    hour, minute, second = clock // 3600, clock // 60 % 60, clock % 60
    months, days = section.names
    half = any(kind == "half" for kind, _ in section.tokens)
    text, shown = [], set()
    for kind, code in section.tokens:
        size = len(code)
        if kind == "elapsed":
            shown.update({"h": "dh", "m": "dhn", "s": "dhns"}[code[0]])
            text.append(str(seconds // {"h": 3600, "m": 60, "s": 1}[code[0]]).zfill(size))
        elif kind == "half":
            text.append(("AM" if hour < 12 else "PM") if len(code) > 3 else code[0] if hour < 12 else code[2])
        elif kind == "date":
            shown.add(code[0])
            first = code[0]
            if first == "m":
                name = months[month - 1]
                text.append(str(month).zfill(size) if size < 3 else name[:3] if size == 3 else name[:1] if size == 5 else name)
            elif first == "d":
                text.append(str(day).zfill(size) if size < 3 else days[weekday][:3] if size == 3 else days[weekday])
                if size > 2:
                    shown.discard("d")
            elif first in "ye":
                text.append(str(year % 100).zfill(2) if size < 3 and first == "y" else str(year))
            elif first == "b":
                text.append(str(year + 543))
            elif first == "h":
                text.append(str((hour % 12 or 12) if half else hour).zfill(size))
            elif first == "n":
                text.append(str(minute).zfill(size))
            elif first == "s":
                whole = code.partition(".")[0]
                text.append(str(second).zfill(len(whole)) + ("." + str(rest).zfill(min(fine, 6)) if "." in code else ""))
        else:
            text.append(code)
    text = " ".join("".join(text).split())
    if not typed:
        return text
    # What the format hides of a typed moment; nobody hides the first of a month or midnight on purpose.
    time = f"{hour:02}:{minute:02}" + (f":{second:02}" if second else "")
    if not shown & set("hns"):
        if "d" not in shown and day > 1 and shown & set("mye"):
            return f"{text} ({year}-{month:02}-{day:02}{' ' + time if clock else ''})"
        return f"{text} {time}" if clock else text
    if seconds >= 86400 and not shown & set("dmye"):
        return f"{text} ({year}-{month:02}-{day:02})"
    if second and "s" not in shown or minute and "n" not in shown and "s" not in shown:
        return f"{text} ({time})"
    return text


def number_text(raw, number_format, typed=True, date1904=False):
    """What Excel shows for a stored number (its text in the file); other texts come back as they are."""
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
    fraction = re.fullmatch(r"-?0*\.?0*(\d+\.?\d*)", raw)
    noisy = fraction is None or "." in raw and len(fraction[1].replace(".", "")) in (16, 17)
    text = format(value, ".15G") if noisy or raw.endswith(".0") or not typed else raw
    # A calculation pasted as a value leaves 0.0090000000000000097, which nobody typed; Excel shows 0.009.
    if len(re.sub("E.*|[-.]", "", raw).strip("0")) > 15 and len(short := format(value, ".13G")) < 12 and "E" not in short:
        text = short
    code = str(number_format or "General")
    with localcontext() as context:
        context.prec = 400  # a double has at most 309 digits before the point
        value = Decimal(text)
        general = text if typed else None
        if code == "General":
            return _general(value, general)
        section, signed = _choose(sections := _sections(code), value)
        sign = "-" if value < 0 and (not signed or _only_coloured(sections, section)) else ""  # colours are not shown here
        size = abs(value)
        if section.kind == "date":
            shown = _moment(section, value, typed, date1904)
            return _general(value, general) if shown is None else shown
        if section.kind == "empty":
            return ""
        if section.kind == "literal":
            shown = " ".join("".join(literal for _, literal in section.tokens).split())
            return f"{shown} ({text})" if typed and value and shown else shown
        if section.kind in {"general", "text"}:
            inner = _general(size, text.lstrip("-") if typed else None)
            shown = "".join(inner if kind in {"general", "@"} else literal for kind, literal in section.tokens)
        else:
            try:
                shown = _number(section.tokens, size, typed)
            except (InvalidOperation, OverflowError):
                shown = _general(size, text.lstrip("-") if typed else None)
    return sign + " ".join(shown.split())


def text_in_format(value, number_format):
    """A text in the text part of its format: "No. "@ puts words around it, ;;; hides it."""
    if number_format in {"General", "@"} or ";" not in number_format and "@" not in number_format:
        return value
    sections = _sections(number_format)
    section = next((section for section in sections if section.kind == "text"), sections[3] if len(sections) == 4 else None)
    if section is None:
        return value
    return "".join(value if kind == "@" else literal for kind, literal in section.tokens).strip(" ") if section.tokens else ""
