"""The numbering of Word: how list labels look, how the lists count, and how deep each list item lies.

A Word file holds only the definitions of its lists; the labels are counted here as Word would do it. docx_structure
uses all of it. legacy_word and rtf_reader fill a ListNumbering from the list tables of their formats, and
html_converter and pptx_reader use the number formats.
"""
import re
from dataclasses import dataclass, field, replace
from typing import NamedTuple
from uuid import uuid4

from lxml import etree

from .docx_xml import build_run, get_value, is_hidden, is_on, paragraph_style_id, to_integer, word_path, word_tag

# Number formats ---------------------------------------------------------------------------------------------

MAX_LETTER_NUMBER = 780  # Word writes higher numbers in digits, also in a list with letters
# Lists that count with a row of signs and double them after the last one.
LETTER_SEQUENCES = {
    "chicago": "*†‡§",
    "russianLower": "абвгдежзиклмнопрстуфхцчшщыэюя",
    "russianUpper": "АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЫЭЮЯ",
    "arabicAlpha": "أبتثجحخدذرزسشصضطظعغفقكلمنهوي",
    "arabicAbjad": "أبجدهوزحطيكلمنسعفصقرشتثخذضظغ",
    "hebrew2": "אבגדהוזחטיכלמנסעפצקרשת",
    "thaiLetters": "กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ",
    "ganada": "가나다라마바사아자차카타파하",
    "chosung": "ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ",
    "ideographTraditional": "甲乙丙丁戊己庚辛壬癸",
    "ideographZodiac": "子丑寅卯辰巳午未申酉戌亥",
    "aiueo": "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン",
    "iroha": "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセスン",
}
LETTER_SEQUENCES.update(aiueoFullWidth=LETTER_SEQUENCES["aiueo"], irohaFullWidth=LETTER_SEQUENCES["iroha"])
NATIVE_DIGITS = {
    "decimalFullWidth": "０１２３４５６７８９",
    "decimalFullWidth2": "０１２３４５６７８９",
    "hindiNumbers": "०१२३४५६७८९",
    "thaiNumbers": "๐๑๒๓๔๕๖๗๘๙",
    "ideographDigital": "〇一二三四五六七八九",
    "taiwaneseDigital": "〇一二三四五六七八九",
    "koreanDigital": "영일이삼사오육칠팔구",
}
# Digits, then the signs for ten, hundred and thousand.
EAST_ASIAN_NUMERALS = {
    "chineseCounting": "〇一二三四五六七八九十百千",
    "chineseCountingThousand": "〇一二三四五六七八九十百千",
    "taiwaneseCounting": "〇一二三四五六七八九十百千",
    "taiwaneseCountingThousand": "〇一二三四五六七八九十百千",
    "japaneseCounting": "〇一二三四五六七八九十百千",
    "japaneseDigitalTenThousand": "〇一二三四五六七八九十百千",
    "chineseLegalSimplified": "零壹贰叁肆伍陆柒捌玖拾佰仟",
    "ideographLegalTraditional": "零壹貳參肆伍陸柒捌玖拾佰仟",
    "japaneseLegal": "〇壱弐参四五六七八九拾百千",
    "koreanCounting": "영일이삼사오육칠팔구십백천",
    "koreanLegal": "영일이삼사오육칠팔구십백천",
}
# The character for 1; those for 2 to 20 follow it.
ENCLOSED_NUMBER_START = {
    "decimalEnclosedCircle": 0x2460,
    "decimalEnclosedCircleChinese": 0x2460,
    "decimalEnclosedParen": 0x2474,
    "decimalEnclosedFullstop": 0x2488,
}
WORDS_BELOW_TWENTY = ("zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen "
                      "sixteen seventeen eighteen nineteen").split()
WORDS_FOR_TENS = "twenty thirty forty fifty sixty seventy eighty ninety".split()
IRREGULAR_ORDINALS = {"one": "first", "two": "second", "three": "third", "five": "fifth", "eight": "eighth",
                      "nine": "ninth", "twelve": "twelfth"}


def letter_number(value):
    """A number in letters: a to z, and then the letter repeated: aa to zz, aaa..."""
    if not 1 <= value <= MAX_LETTER_NUMBER:
        return str(value)
    return chr(ord("a") + (value - 1) % 26) * ((value - 1) // 26 + 1)


def roman_number(value):
    """A number in small Roman numerals; those go up to 3999."""
    if not 0 < value < 4000:
        return str(value)
    result = ""
    for number, numeral in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
                            (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        count, value = divmod(value, number)
        result += numeral * count
    return result


def _number_in_words(value):
    """An English number below a million."""
    if value < 20:
        return WORDS_BELOW_TWENTY[value]
    if value < 100:
        return WORDS_FOR_TENS[value // 10 - 2] + ("-" + WORDS_BELOW_TWENTY[value % 10] if value % 10 else "")
    size, name = (1000, "thousand") if value >= 1000 else (100, "hundred")
    return f"{_number_in_words(value // size)} {name}" + (" " + _number_in_words(value % size) if value % size else "")


def _ordinal_in_words(value):
    before, last_word = re.fullmatch(r"(.*?)(\w+)", _number_in_words(value)).groups()
    regular = last_word[:-1] + "ieth" if last_word.endswith("y") else last_word + "th"
    return before + IRREGULAR_ORDINALS.get(last_word, regular)


def _east_asian_number(value, signs):
    """A Chinese, Japanese or Korean number below ten thousand."""
    zero = signs[0]
    text = ""
    for size, size_sign in ((1000, signs[12]), (100, signs[11]), (10, signs[10]), (1, "")):
        digit = value // size % 10
        text += signs[digit] + size_sign if digit else zero
    text = re.sub(f"{zero}+", zero, text).strip(zero)
    return text[1:] if 10 <= value < 20 else text  # "ten", not "one ten"


def _hebrew_number(value):
    """A number below 400 in Hebrew letters; 15 and 16 are 9 + 6 and 9 + 7, as 10 + 5 and 10 + 6 spell a name of God."""
    last_two_digits = value % 100
    tens = "" if last_two_digits in {15, 16} else " יכלמנסעפצ"[value // 10 % 10].strip()
    ones = {15: "טו", 16: "טז"}.get(last_two_digits) or " אבגדהוזחט"[value % 10].strip()
    return " קרש"[value // 100].strip() + tens + ones


def format_list_number(value, number_format):
    """A number as Word shows it in a list; the formats are those of w:numFmt, or "%03d" for a custom one."""
    if number_format in {"lowerLetter", "upperLetter"}:
        return letter_number(value) if number_format == "lowerLetter" else letter_number(value).upper()
    if number_format in {"lowerRoman", "upperRoman"}:
        return roman_number(value) if number_format == "lowerRoman" else roman_number(value).upper()
    if number_format.startswith("%0"):
        return number_format % value
    if number_format == "decimalZero":
        return f"{value:02d}"
    if number_format == "ordinal":
        suffix = "th" if 10 <= value % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(value % 10, "th")
        return f"{value}{suffix}"
    if number_format == "cardinalText" and 0 <= value < 1000000:
        return _number_in_words(value).capitalize()
    if number_format == "ordinalText" and 0 <= value < 1000000:
        return _ordinal_in_words(value).capitalize()
    if number_format == "hex":
        return f"{value:X}"
    if number_format == "numberInDash":
        return f"- {value} -"
    if number_format == "none":
        return ""
    if number_format in LETTER_SEQUENCES and 0 < value <= MAX_LETTER_NUMBER:
        letters = LETTER_SEQUENCES[number_format]
        return letters[(value - 1) % len(letters)] * ((value - 1) // len(letters) + 1)
    if number_format == "hebrew1" and 0 < value < 400:
        return _hebrew_number(value)
    if number_format in NATIVE_DIGITS:
        return "".join(NATIVE_DIGITS[number_format][int(digit)] for digit in str(abs(value)))
    if number_format in EAST_ASIAN_NUMERALS and 0 < value < 10000:
        return _east_asian_number(value, EAST_ASIAN_NUMERALS[number_format])
    if number_format in ENCLOSED_NUMBER_START and 0 < value <= 20:
        return chr(ENCLOSED_NUMBER_START[number_format] + value - 1)
    return str(value)


# Indents ----------------------------------------------------------------------------------------------------

# Word measures in twips, twentieths of a point.
TWIPS_PER_UNIT = {None: 1, "pt": 20, "in": 1440, "cm": 567, "mm": 56.7, "pc": 240, "pi": 240}
INDENT_TOLERANCE = 100  # twips; a smaller difference between two indents means nothing


def _parse_twips(value):
    """A length in twips, or None."""
    match = re.match(r"(-?[0-9]{1,6}(?:\.[0-9]{1,6})?)(pt|in|cm|mm|pc|pi)?", value or "")
    return None if match is None else round(float(match[1]) * TWIPS_PER_UNIT[match[2]])


def _read_indent(properties):
    """(left indent, first line relative to it) of paragraph properties in twips; None for what is not set."""
    indent = None if properties is None else properties.find(word_tag("ind"))
    if indent is None:
        return None, None
    left = _parse_twips(indent.get(word_tag("left"), indent.get(word_tag("start"))))
    hanging = _parse_twips(indent.get(word_tag("hanging")))
    first_line = _parse_twips(indent.get(word_tag("firstLine"))) if hanging is None else -hanging
    return left, first_line


def _paragraph_indent(properties, style, styles, level=None, is_direct=False):
    """(left indent, first line relative to it) of a paragraph in twips.

    ``level`` is its ListLevel, which has an indent too; ``is_direct`` tells that the paragraph itself names the list,
    not its style. What stands nearer to the paragraph wins.
    """
    indents = [_read_indent(properties)]
    if level and is_direct:
        indents.append(level.indent)
    for style_element in styles.chain(style):
        indents.append(_read_indent(style_element.find(word_tag("pPr"))))
        if level and not is_direct and style_element.find(word_path("pPr", "numPr")) is not None:
            indents.append(level.indent)
    left, first_line = (next((value for value in values if value is not None), 0) for values in zip(*indents))
    return left, first_line


# Counting ---------------------------------------------------------------------------------------------------

@dataclass(frozen=True)
class ListLevel:
    """One level of a list definition."""

    start: int
    number_format: str  # as format_list_number takes it, or "bullet"
    template: str  # the label; %1 to %9 stand for the numbers of the levels
    restart: int | None  # only levels up to this one (the first is 1) make it count anew; 0: none does; None: all do
    is_legal: bool  # every number in the label is in decimal digits, as legal texts need it
    linked_style: str | None = None  # the paragraph style that puts a paragraph on this level
    indent: tuple = (None, None)  # (left indent, first line relative to it)
    is_hidden: bool = False
    is_tight: bool = False  # nothing stands between the label and the text


def _read_level(node):
    """The ListLevel of a w:lvl element."""
    # A custom format stands before a plain one, which is for older versions of Word.
    format_node = next(node.iter(word_tag("numFmt")), None)
    number_format = get_value(format_node, "decimal")
    if number_format == "custom":  # an example: "001, 002, 003, ..."
        first_number = (format_node.get(word_tag("format")) or "").split(",")[0].strip()
        number_format = f"%0{min(len(first_number), 9)}d"
    restart, legal = node.find(word_tag("lvlRestart")), node.find(word_tag("isLgl"))
    return ListLevel(
        start=to_integer(get_value(node.find(word_tag("start")))),
        number_format=number_format,
        template=get_value(node.find(word_tag("lvlText")), "")[:255],
        restart=None if restart is None else to_integer(get_value(restart), 1),
        is_legal=legal is not None and is_on(legal),
        linked_style=get_value(node.find(word_tag("pStyle"))),
        indent=_read_indent(node.find(word_tag("pPr"))),
        is_hidden=bool(is_hidden(node.find(word_tag("rPr")))),
        is_tight=get_value(node.find(word_tag("suff"))) == "nothing",
    )


class ListNumbering:
    """Counts the lists as Word does, when asked for the labels in the order of the document."""

    def __init__(self, root, styles=None):
        """``root`` is the numbering part, or None: a reader of another format fills ``lists_by_id`` itself."""
        self.lists_by_id = {}  # {list id: (id of its definition, {level: ListLevel}, {level: start of this list})}
        self.counters = {}  # {definition id: {level: number of its last item}}
        self.started_levels = set()  # (list id, level) that had an item
        if root is not None:
            self._read_lists(root, styles)

    def _read_lists(self, root, styles):
        """Fill ``lists_by_id``: each w:num of the part refers to a w:abstractNum and may change its levels."""
        definitions = {}  # {definition id: ({level: ListLevel}, the list style that has the levels instead)}
        for node in root.findall(word_tag("abstractNum")):
            levels = {to_integer(level.get(word_tag("ilvl"))): _read_level(level)
                      for level in node.findall(word_tag("lvl"))}
            definitions[node.get(word_tag("abstractNumId"))] = levels, get_value(node.find(word_tag("numStyleLink")))
        lists = root.findall(word_tag("num"))
        definition_by_list = {node.get(word_tag("numId")): get_value(node.find(word_tag("abstractNumId")))
                              for node in lists}
        for node in lists:
            definition_id = definition_by_list[node.get(word_tag("numId"))]
            levels, list_style = definitions.get(definition_id, ({}, None))
            if list_style and not levels and styles is not None:
                style_list, _ = styles.numbering(list_style, "numbering")
                definition_id = definition_by_list.get(style_list, definition_id)
                levels = definitions.get(definition_id, ({},))[0]
            levels, starts = dict(levels), {}
            for override in node.findall(word_tag("lvlOverride")):
                index = to_integer(override.get(word_tag("ilvl")))
                if override.find(word_tag("lvl")) is not None:
                    new_level = override.find(word_tag("lvl"))
                    if new_level.find(word_tag("start")) is None and index in levels:
                        levels[index] = replace(_read_level(new_level), start=levels[index].start)
                    else:
                        levels[index] = _read_level(new_level)
                if override.find(word_tag("startOverride")) is not None:
                    starts[index] = to_integer(get_value(override.find(word_tag("startOverride"))))
            self.lists_by_id[node.get(word_tag("numId"))] = (definition_id, levels, starts)

    def next_label(self, list_id, level_index):
        """(kind, label) of the next item on a level of a list, or None when the file does not define them.

        The kind is "ordered", "bullet" (without a label) or "none" for an item that shows nothing.
        """
        entry = self.lists_by_id.get(list_id)
        if entry is None or level_index not in entry[1]:
            return None
        definition_id, levels, starts = entry
        counters = self.counters.setdefault(definition_id, {})
        level = levels[level_index]
        # Lists with the same definition count on together, but a level with a start of its own begins anew there.
        if level_index in starts and (list_id, level_index) not in self.started_levels:
            counters[level_index] = starts[level_index]
        elif level_index in counters:
            counters[level_index] += 1
        else:
            counters[level_index] = starts.get(level_index, level.start)
        self.started_levels.add((list_id, level_index))
        for index in range(level_index):  # an outer level without an item counts as if it had its first one
            if index in levels:
                counters.setdefault(index, levels[index].start)
        _forget_levels(counters, [deeper for deeper in counters if deeper > level_index
                                  and _restarts_after(levels.get(deeper), level_index)])
        if level.number_format == "bullet" or re.fullmatch("[\ue000-\uf8ff]", level.template):
            # Words in place of a bullet, such as "Note:", are text to the reader.
            has_words = len(re.findall(r"[^\W\d_]", level.template)) > 1
            words = level.template.strip() if has_words else ""
            return ("ordered", words) if words else ("bullet", "")
        label = "" if level.is_hidden else _fill_template(level, levels, counters)
        return ("ordered", label) if label else ("none", "")


def _forget_levels(counters, levels):
    """Let these levels begin with their first number again."""
    for level in levels:
        del counters[level]


def _restarts_after(level, outer_index):
    """Whether a level counts anew after an item of an outer level; outer_index is 0 for the first level."""
    return level is None or level.restart is None or level.restart != 0 and outer_index < level.restart


def _fill_template(level, levels, counters):
    """The label of an item: the template of its level with the current numbers."""
    def number_of_level(match):
        index = int(match[1]) - 1
        counted = levels.get(index)
        value = counters.get(index, counted.start if counted else 1)
        if counted is None or level.is_legal and counted.number_format != "none":
            return str(value)
        return format_list_number(value, counted.number_format)

    return re.sub(r"%([1-9])", number_of_level, level.template).strip()


# Labels in the document -------------------------------------------------------------------------------------

class ListLabel(NamedTuple):
    """What a list token in the text stands for."""

    kind: str  # "ordered", "bullet", or "inside" for a paragraph that goes on with the item before it
    text: str
    depth: int  # how many list items this one lies in
    is_tight: bool = False  # no space follows the label


@dataclass
class ListItem:
    """A numbered paragraph: its label and its place in the list."""

    kind: str
    label: str
    is_tight: bool
    definition_id: str  # of the list definition it counts in
    level: int
    token_run: object  # the run that holds its token


def new_list_token():
    """A word that stands for a list label until the Markdown is finished."""
    return "HDMLIST" + uuid4().hex.upper()


def add_run_at_start(paragraph, run):
    """Put a run before the text of a paragraph."""
    properties = paragraph.find(word_tag("pPr"))
    if properties is None:
        paragraph.insert(0, run)
    else:
        properties.addnext(run)


def label_lists(root, numbering, styles, structure):
    """Put a token at the start of each numbered paragraph and switch its numbering off; ``structure`` gets the label.

    Returns {paragraph: ListItem} of these and {paragraph: (left indent, first line relative to it)} of all paragraphs.
    """
    items, indents = {}, {}
    for paragraph in root.iter(word_tag("p")):
        properties = paragraph.find(word_tag("pPr"))
        style = paragraph_style_id(properties)
        list_id, level_index, is_direct = _find_list(properties, style, numbering, styles)
        label = numbering.next_label(list_id, level_index) if list_id and list_id != "0" else None
        if label is None:
            indents[paragraph] = _paragraph_indent(properties, style, styles)
            continue
        kind, text = label
        definition_id, levels, _ = numbering.lists_by_id[list_id]
        level = levels[level_index]
        indents[paragraph] = _paragraph_indent(properties, style, styles, level, is_direct)
        _switch_numbering_off(paragraph, properties)
        if kind == "none":
            continue
        # "List Bullet 2" is its own list with one level; how deep it lies is in the name of the style.
        depth_in_name = re.fullmatch(r"list (?:bullet|number) ([2-5])", styles.name(style))
        if depth_in_name and level_index == 0:
            level_index = int(depth_in_name[1]) - 1
        token = new_list_token()
        token_run = build_run(token)
        add_run_at_start(paragraph, token_run)
        items[paragraph] = ListItem(kind, text, level.is_tight, definition_id, level_index, token_run)
        structure.lists[token] = ListLabel(kind, text, 0, level.is_tight)
    return items, indents


def _find_list(properties, style, numbering, styles):
    """(list id, level, whether the paragraph itself names the list) of a paragraph; its style may name both."""
    own = None if properties is None else properties.find(word_tag("numPr"))
    if own is not None and own.find(word_tag("numId")) is not None:
        return get_value(own.find(word_tag("numId"))), to_integer(get_value(own.find(word_tag("ilvl")))), True
    list_id, level = styles.numbering(style)
    if own is not None and own.find(word_tag("ilvl")) is not None:
        level = get_value(own.find(word_tag("ilvl")))
    elif list_id in numbering.lists_by_id:
        _, levels, _ = numbering.lists_by_id[list_id]
        level_by_style = {entry.linked_style: index for index, entry in levels.items() if entry.linked_style}
        if level_by_style:
            style_ids = (entry.get(word_tag("styleId")) for entry in styles.chain(style))
            level = next((str(level_by_style[style_id]) for style_id in style_ids if style_id in level_by_style), level)
    return list_id, to_integer(level), False


def _switch_numbering_off(paragraph, properties):
    """Give a paragraph the list id 0, which means no list; otherwise mammoth would number it by its style."""
    if properties is None:
        properties = etree.Element(word_tag("pPr"))
        paragraph.insert(0, properties)
    numbering = properties.find(word_tag("numPr"))
    if numbering is not None:
        properties.remove(numbering)
    no_list = etree.Element(word_tag("numPr"))
    etree.SubElement(no_list, word_tag("ilvl")).set(word_tag("val"), "0")
    etree.SubElement(no_list, word_tag("numId")).set(word_tag("val"), "0")
    style = properties.find(word_tag("pStyle"))
    properties.insert(0 if style is None else properties.index(style) + 1, no_list)


# Depth of the items -----------------------------------------------------------------------------------------

class _OpenItem(NamedTuple):
    """A list item that later paragraphs may still lie in."""

    definition_id: str
    level: int
    label_position: int  # from the left margin, in twips
    text_position: int


@dataclass
class _OpenItems:
    """The open items of one part of the document, such as its body or a table cell, each lying in the one before."""

    items: list = field(default_factory=list)
    is_interrupted: bool = False  # a paragraph that belongs to none of them came after them
    other_indent: int = 0  # the left indent of that paragraph


def nest_lists(root, items, indents, styles, structure):
    """Set how deep each list item lies, also between list definitions, and find the paragraphs that belong to one."""
    open_items_by_container = {}
    for paragraph in root.iter(word_tag("p")):
        properties = paragraph.find(word_tag("pPr"))
        style = paragraph_style_id(properties)
        item = items.get(paragraph)
        open_items = open_items_by_container.setdefault(_find_container(paragraph), _OpenItems())
        if styles.is_heading(style):
            open_items.items.clear()
            if item is not None and item.kind == "bullet":
                paragraph.remove(item.token_run)
        elif item is not None:
            _nest_item(item, indents[paragraph], open_items, structure)
        elif style != "HDMCode" and _has_content(paragraph):
            _continue_item(paragraph, properties, indents[paragraph], open_items, structure)


def _find_container(paragraph):
    """What a paragraph stands in, apart from content controls and tracked changes."""
    container = paragraph.getparent()
    while container.tag in {word_tag(name) for name in ("sdt", "sdtContent", "customXml", "ins", "moveTo")}:
        container = container.getparent()
    return container


def _has_content(paragraph):
    return (any((node.text or "").strip() for node in paragraph.iter(word_tag("t")))
            or paragraph.find(f".//{word_tag('drawing')}") is not None
            or paragraph.find(f".//{word_tag('pict')}") is not None)


def _nest_item(item, indent, open_items, structure):
    """Close the open items that a new one does not lie in, and note how many are left."""
    left, first_line = indent
    label_position = left + first_line
    entries = open_items.items
    if open_items.is_interrupted and all(entry.definition_id != item.definition_id for entry in entries):
        entries.clear()
    for index, entry in enumerate(entries):
        if entry.definition_id == item.definition_id and entry.level >= item.level:
            del entries[index:]
            break
    while entries and not _lies_in(item, label_position, entries[-1]):
        entries.pop()
    structure.lists[item.token_run[0].text] = ListLabel(item.kind, item.label, len(entries), item.is_tight)
    entries.append(_OpenItem(item.definition_id, item.level, label_position, left))
    open_items.is_interrupted = False


def _lies_in(item, label_position, outer):
    """Whether a new item lies in an open one: by its level, and between two list definitions by its indent."""
    if outer.definition_id == item.definition_id:
        return item.level > outer.level
    distance = label_position - outer.label_position
    return distance > INDENT_TOLERANCE or distance > -INDENT_TOLERANCE and item.level > outer.level


def _continue_item(paragraph, properties, indent, open_items, structure):
    """Mark a paragraph without a label that is indented like the text of an open item: it belongs to that item."""
    left, _ = indent
    entries = open_items.items
    owner = next((index for index in reversed(range(len(entries)))
                  if abs(left - entries[index].text_position) <= 2 * INDENT_TOLERANCE), None)
    alignment = None if properties is None else get_value(properties.find(word_tag("jc")))
    if (owner is None or open_items.is_interrupted or left <= open_items.other_indent + INDENT_TOLERANCE
            or alignment in {"center", "right", "end"}):
        open_items.is_interrupted, open_items.other_indent = True, left
        return
    del entries[owner + 1:]
    token = new_list_token()
    structure.lists[token] = ListLabel("inside", "", owner)
    add_run_at_start(paragraph, build_run(token))
