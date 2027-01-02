"""Writes the equations of Word as LaTeX. Word stores them as OMML (Office Math Markup Language).

Taken from Microsoft MarkItDown 0.1.9 (MIT, Copyright (c) Microsoft Corporation), which adapted it
from dwml (Apache-2.0, https://github.com/xiilei/dwml). Importing MarkItDown itself would load its
file-type model and ONNX Runtime for every converted file. Changes here: both files joined, the
unused loaders left out, and nothing dropped any more from scripts before a letter, boxes, phantoms,
brackets with several parts, runs with several texts, accents and group characters without a LaTeX
name, and limits under any word; the classes became functions. See THIRD_PARTY_NOTICES.md.
"""

_MATH = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
_SPECIAL_CHARACTERS = frozenset("{}_^#&$%~")
_LINE_BREAK = "\\\\"

# {the sign of Word: the LaTeX that puts it over or under the letters}
_ACCENTS = {
    # Top accents
    "\u0300": "\\grave{{{0}}}",
    "\u0301": "\\acute{{{0}}}",
    "\u0302": "\\hat{{{0}}}",
    "\u0303": "\\tilde{{{0}}}",
    "\u0304": "\\bar{{{0}}}",
    "\u0305": "\\overline{{{0}}}",
    "\u0306": "\\breve{{{0}}}",
    "\u0307": "\\dot{{{0}}}",
    "\u0308": "\\ddot{{{0}}}",
    "\u0309": "\\ovhook{{{0}}}",
    "\u030a": "\\ocirc{{{0}}}",
    "\u030c": "\\check{{{0}}}",
    "\u0310": "\\candra{{{0}}}",
    "\u0312": "\\oturnedcomma{{{0}}}",
    "\u0315": "\\ocommatopright{{{0}}}",
    "\u031a": "\\droang{{{0}}}",
    "\u0338": "\\not{{{0}}}",
    "\u033f": "\\overline{{\\overline{{{0}}}}}",
    "\u20d0": "\\leftharpoonaccent{{{0}}}",
    "\u20d1": "\\rightharpoonaccent{{{0}}}",
    "\u20d2": "\\vertoverlay{{{0}}}",
    "\u20d6": "\\overleftarrow{{{0}}}",
    "\u20d7": "\\vec{{{0}}}",
    "\u20db": "\\dddot{{{0}}}",
    "\u20dc": "\\ddddot{{{0}}}",
    "\u20e1": "\\overleftrightarrow{{{0}}}",
    "\u20e7": "\\annuity{{{0}}}",
    "\u20e9": "\\widebridgeabove{{{0}}}",
    "\u20f0": "\\asteraccent{{{0}}}",
    # Bottom accents
    "\u0330": "\\wideutilde{{{0}}}",
    "\u0331": "\\underbar{{{0}}}",
    "\u20e8": "\\threeunderdot{{{0}}}",
    "\u20ec": "\\underrightharpoondown{{{0}}}",
    "\u20ed": "\\underleftharpoondown{{{0}}}",
    "\u20ee": "\\underleftarrow{{{0}}}",
    "\u20ef": "\\underrightarrow{{{0}}}",
    # Over | group
    "\u23b4": "\\overbracket{{{0}}}",
    "\u23dc": "\\overparen{{{0}}}",
    "\u23de": "\\overbrace{{{0}}}",
    # Under| group
    "\u23b5": "\\underbracket{{{0}}}",
    "\u23dd": "\\underparen{{{0}}}",
    "\u23df": "\\underbrace{{{0}}}",
}

_BIG_OPERATORS = {
    "\u2140": "\\Bbbsum",
    "\u220f": "\\prod",
    "\u2210": "\\coprod",
    "\u2211": "\\sum",
    "\u222b": "\\int",
    "\u22c0": "\\bigwedge",
    "\u22c1": "\\bigvee",
    "\u22c2": "\\bigcap",
    "\u22c3": "\\bigcup",
    "\u2a00": "\\bigodot",
    "\u2a01": "\\bigoplus",
    "\u2a02": "\\bigotimes",
}

# {character: LaTeX command}
SYMBOL_COMMANDS = {
    # Greek letters
    "\U0001d6fc": "\\alpha ",
    "\U0001d6fd": "\\beta ",
    "\U0001d6fe": "\\gamma ",
    "\U0001d6ff": "\\delta ",
    "\U0001d700": "\\epsilon ",
    "\U0001d701": "\\zeta ",
    "\U0001d702": "\\eta ",
    "\U0001d703": "\\theta ",
    "\U0001d704": "\\iota ",
    "\U0001d705": "\\kappa ",
    "\U0001d706": "\\lambda ",
    "\U0001d707": "\\mu ",
    "\U0001d708": "\\nu ",
    "\U0001d709": "\\xi ",
    "\U0001d70a": "\\omicron ",
    "\U0001d70b": "\\pi ",
    "\U0001d70c": "\\rho ",
    "\U0001d70d": "\\varsigma ",
    "\U0001d70e": "\\sigma ",
    "\U0001d70f": "\\tau ",
    "\U0001d710": "\\upsilon ",
    "\U0001d711": "\\phi ",
    "\U0001d712": "\\chi ",
    "\U0001d713": "\\psi ",
    "\U0001d714": "\\omega ",
    "\U0001d715": "\\partial ",
    "\U0001d716": "\\varepsilon ",
    "\U0001d717": "\\vartheta ",
    "\U0001d718": "\\varkappa ",
    "\U0001d719": "\\varphi ",
    "\U0001d71a": "\\varrho ",
    "\U0001d71b": "\\varpi ",
    # Relation symbols
    "\u2190": "\\leftarrow ",
    "\u2191": "\\uparrow ",
    "\u2192": "\\rightarrow ",
    "\u2193": "\\downarrow ",
    "\u2194": "\\leftrightarrow ",
    "\u2195": "\\updownarrow ",
    "\u2196": "\\nwarrow ",
    "\u2197": "\\nearrow ",
    "\u2198": "\\searrow ",
    "\u2199": "\\swarrow ",
    "\u22ee": "\\vdots ",
    "\u22ef": "\\cdots ",
    "\u22f0": "\\adots ",
    "\u22f1": "\\ddots ",
    "\u2260": "\\ne ",
    "\u2264": "\\leq ",
    "\u2265": "\\geq ",
    "\u2266": "\\leqq ",
    "\u2267": "\\geqq ",
    "\u2268": "\\lneqq ",
    "\u2269": "\\gneqq ",
    "\u226a": "\\ll ",
    "\u226b": "\\gg ",
    "\u2208": "\\in ",
    "\u2209": "\\notin ",
    "\u220b": "\\ni ",
    "\u220c": "\\nni ",
    # Ordinary symbols
    "\u221e": "\\infty ",
    # Binary relations
    "\u00b1": "\\pm ",
    "\u2213": "\\mp ",
    # Italic, Latin, uppercase
    "\U0001d434": "A",
    "\U0001d435": "B",
    "\U0001d436": "C",
    "\U0001d437": "D",
    "\U0001d438": "E",
    "\U0001d439": "F",
    "\U0001d43a": "G",
    "\U0001d43b": "H",
    "\U0001d43c": "I",
    "\U0001d43d": "J",
    "\U0001d43e": "K",
    "\U0001d43f": "L",
    "\U0001d440": "M",
    "\U0001d441": "N",
    "\U0001d442": "O",
    "\U0001d443": "P",
    "\U0001d444": "Q",
    "\U0001d445": "R",
    "\U0001d446": "S",
    "\U0001d447": "T",
    "\U0001d448": "U",
    "\U0001d449": "V",
    "\U0001d44a": "W",
    "\U0001d44b": "X",
    "\U0001d44c": "Y",
    "\U0001d44d": "Z",
    # Italic, Latin, lowercase
    "\U0001d44e": "a",
    "\U0001d44f": "b",
    "\U0001d450": "c",
    "\U0001d451": "d",
    "\U0001d452": "e",
    "\U0001d453": "f",
    "\U0001d454": "g",
    # U+1D455 is reserved: the math italic small h is unified with U+210E
    "\u210e": "h",
    "\U0001d456": "i",
    "\U0001d457": "j",
    "\U0001d458": "k",
    "\U0001d459": "l",
    "\U0001d45a": "m",
    "\U0001d45b": "n",
    "\U0001d45c": "o",
    "\U0001d45d": "p",
    "\U0001d45e": "q",
    "\U0001d45f": "r",
    "\U0001d460": "s",
    "\U0001d461": "t",
    "\U0001d462": "u",
    "\U0001d463": "v",
    "\U0001d464": "w",
    "\U0001d465": "x",
    "\U0001d466": "y",
    "\U0001d467": "z",
}

# {name of a function: its LaTeX, with the place of what it is applied to}
_FUNCTIONS = {
    "sin": "\\sin({argument})",
    "cos": "\\cos({argument})",
    "tan": "\\tan({argument})",
    "arcsin": "\\arcsin({argument})",
    "arccos": "\\arccos({argument})",
    "arctan": "\\arctan({argument})",
    "arccot": "\\operatorname{arccot}({argument})",
    "sinh": "\\sinh({argument})",
    "cosh": "\\cosh({argument})",
    "tanh": "\\tanh({argument})",
    "coth": "\\coth({argument})",
    "sec": "\\sec({argument})",
    "csc": "\\csc({argument})",
    "log": "\\log({argument})",
    "ln": "\\ln({argument})",
    "exp": "\\exp({argument})",
    "det": "\\det({argument})",
    "gcd": "\\gcd({argument})",
    "lcm": "\\operatorname{lcm}({argument})",
    "lim": "\\lim({argument})",
    "max": "\\max({argument})",
    "min": "\\min({argument})",
    "sup": "\\sup({argument})",
    "inf": "\\inf({argument})",
    "dim": "\\dim({argument})",
    "ker": "\\ker({argument})",
    "hom": "\\hom({argument})",
    "deg": "\\deg({argument})",
    "arg": "\\arg({argument})",
}

_ARGUMENT = "{argument}"

_BARS = {"top": "\\overline{{{0}}}", "bot": "\\underline{{{0}}}"}

_FRACTIONS = {
    "bar": "\\frac{{{numerator}}}{{{denominator}}}",
    "skw": r"^{{{numerator}}}/_{{{denominator}}}",
    "noBar": "\\genfrac{{}}{{}}{{0pt}}{{}}{{{numerator}}}{{{denominator}}}",
    "lin": "{{{numerator}}}/{{{denominator}}}",
}

_LIMITS_BELOW = {
    "lim": "\\lim_{{{limit}}}",
    "max": "\\max_{{{limit}}}",
    "min": "\\min_{{{limit}}}",
}


def equation_to_latex(element) -> str:
    """The LaTeX of an oMath element, which needs the properties ("fPr", "naryPr"...) of each of its objects."""
    return _children_to_latex(element)


def escape_latex(text):
    """Put a backslash before the signs that are commands in LaTeX, unless there is one."""
    output, previous = [], ""
    for char in text.replace("\\\\", "\\"):
        if char in _SPECIAL_CHARACTERS and previous != "\\":
            output.append("\\")
        output.append(char)
        previous = char
    return "".join(output)


def _tag_name(element):
    return element.tag.removeprefix(_MATH)


class _Properties:
    """The properties of an object, such as its sign: {name: value}, and line breaks as LaTeX."""

    def __init__(self, element):
        children = [child for child in element if child.tag.startswith(_MATH)]
        self.values = {_tag_name(child): child.get(_MATH + "val") for child in children}
        self.line_breaks = _LINE_BREAK * sum(_tag_name(child) == "brk" for child in children)

    def get(self, name):
        return self.values.get(name)


def _convert_children(element, only=()):
    """[(tag name, LaTeX or _Properties)] of the children that are part of an equation."""
    converted = []
    for child in element:
        name = _tag_name(child)
        if not child.tag.startswith(_MATH) or only and name not in only:
            continue
        if name in _CONVERTERS:
            converted.append((name, _CONVERTERS[name](child)))
        elif name in _PLAIN_CONTAINERS:
            converted.append((name, _children_to_latex(child)))
        elif name.endswith("Pr"):
            converted.append((name, _Properties(child)))
    return converted


def _children_to_latex(element, only=()):
    return "".join(content.line_breaks if isinstance(content, _Properties) else content
                   for _, content in _convert_children(element, only))


def _run_to_latex(element):
    """The characters of an r element; those with a LaTeX command become that command."""
    text = "".join(node.text or "" for node in element.findall(_MATH + "t"))
    return escape_latex("".join(SYMBOL_COMMANDS.get(char, char) for char in text))


def _accent_to_latex(element):
    parts = dict(_convert_children(element))
    sign, base = parts["accPr"].get("chr"), parts["e"]
    if sign is None:
        return f"\\hat{{{base}}}"
    if sign in _ACCENTS:
        return _ACCENTS[sign].format(base)
    return f"\\overset{{{escape_latex(sign)}}}{{{base}}}" if sign else base


def _bar_to_latex(element):
    parts = dict(_convert_children(element))
    properties = parts["barPr"]
    return properties.line_breaks + _BARS.get(properties.get("pos"), _BARS["top"]).format(parts["e"])


def _brackets_to_latex(element):
    """Brackets around one or more parts."""
    parts = _convert_children(element)
    properties = next(content for name, content in parts if name == "dPr")

    def read_sign(name, default):
        sign = properties.get(name)
        return default if sign is None else SYMBOL_COMMANDS.get(sign, sign)

    separator = escape_latex(read_sign("sepChr", "|"))
    left, right = (escape_latex(read_sign(name, default)) or "."  # "." is no bracket at all
                   for name, default in (("begChr", "("), ("endChr", ")")))
    content = separator.join(content for name, content in parts if name == "e")
    return f"{properties.line_breaks}\\left{left}{content}\\right{right}"


def _scripts_before_to_latex(element):
    """A letter with small signs before it, as in the symbol of an isotope."""
    parts = dict(_convert_children(element))
    return "{}" + parts.get("sub", "") + parts.get("sup", "") + parts["e"]


def _framed_box_to_latex(element):
    return f"\\boxed{{{_children_to_latex(element, only=('e',))}}}"


def _phantom_to_latex(element):
    """A part that takes the room of its content, and shows it unless "show" is off."""
    parts = dict(_convert_children(element))
    is_hidden = "phantPr" in parts and parts["phantPr"].get("show") in ("0", "off", "false")
    return f"\\phantom{{{parts['e']}}}" if is_hidden else parts["e"]


def _subscript_to_latex(element):
    return f"_{{{_children_to_latex(element)}}}"


def _superscript_to_latex(element):
    return f"^{{{_children_to_latex(element)}}}"


def _fraction_to_latex(element):
    parts = dict(_convert_children(element))
    properties = parts["fPr"]
    template = _FRACTIONS.get(properties.get("type"), _FRACTIONS["bar"])
    return properties.line_breaks + template.format(numerator=parts.get("num", ""), denominator=parts.get("den", ""))


def _function_to_latex(element):
    """A function and what it is applied to, such as sin x."""
    parts = dict(_convert_children(element))
    return parts["fName"].replace(_ARGUMENT, parts["e"])


def _function_name_to_latex(element):
    """The name of a function, with ``_ARGUMENT`` where its argument belongs."""
    output = []
    name = ""  # Word may split it over several runs, for example where the format changes

    def add_name():
        if name:
            output.append(_FUNCTIONS.get(name) or rf"\operatorname{{{name}}}({_ARGUMENT})")

    for tag_name, content in _convert_children(element):
        if tag_name == "r":
            name += content
        else:
            add_name()
            name = ""
            output.append(content.line_breaks if isinstance(content, _Properties) else content)
    add_name()
    latex = "".join(output)
    return latex if _ARGUMENT in latex else latex + _ARGUMENT


def _group_sign_to_latex(element):
    """A sign over or under a group, such as a brace or an arrow."""
    parts = dict(_convert_children(element))
    properties, base = parts["groupChrPr"], parts["e"]
    sign = properties.get("chr")
    if sign is None:
        return f"{properties.line_breaks}\\underbrace{{{base}}}"
    if sign in _ACCENTS:
        return properties.line_breaks + _ACCENTS[sign].format(base)
    if not sign:
        return base
    # The arrow of a reaction with words above or below it.
    command = "\\underset" if properties.get("pos") == "top" else "\\overset"
    return f"{command}{{{base}}}{{{SYMBOL_COMMANDS.get(sign, escape_latex(sign)).strip()}}}"


def _root_to_latex(element):
    parts = dict(_convert_children(element))
    degree = f"[{parts['deg']}]" if parts.get("deg") else ""
    return f"\\sqrt{degree}{{{parts.get('e', '')}}}"


def _equation_array_to_latex(element):
    # An ampersand only lines the rows up; Word never shows it.
    rows = [content.replace("\\&", "") for _, content in _convert_children(element, only=("e",))]
    return f"\\begin{{array}}{{c}}{_LINE_BREAK.join(rows)}\\end{{array}}"


def _limit_below_to_latex(element):
    parts = dict(_convert_children(element, only=("e", "lim")))
    base, limit = parts["e"], parts.get("lim", "")
    if base in _LIMITS_BELOW:
        return _LIMITS_BELOW[base].format(limit=limit)
    return f"\\underset{{{limit}}}{{{base}}}"


def _limit_above_to_latex(element):
    parts = dict(_convert_children(element, only=("e", "lim")))
    return f"\\overset{{{parts.get('lim', '')}}}{{{parts.get('e', '')}}}"


def _limit_to_latex(element):
    return _children_to_latex(element).replace("\\rightarrow", "\\to")


def _matrix_to_latex(element):
    rows = [content for name, content in _convert_children(element) if name == "mr"]
    return f"\\begin{{matrix}}{_LINE_BREAK.join(rows)}\\end{{matrix}}"


def _matrix_row_to_latex(element):
    return "&".join(content for _, content in _convert_children(element, only=("e",)))


def _big_operator_to_latex(element):
    """A sum, product or integral with its limits."""
    output = []
    operator = ""
    for _, content in _convert_children(element):
        if isinstance(content, _Properties):
            sign = content.get("chr")
            operator = _BIG_OPERATORS.get(sign, sign)
        else:
            output.append(content)
    return operator + "".join(output)


# Elements whose content is written as it is.
_PLAIN_CONTAINERS = frozenset(("box", "sSub", "sSup", "sSubSup", "num", "den", "deg", "e"))
_CONVERTERS = {
    "acc": _accent_to_latex,
    "bar": _bar_to_latex,
    "borderBox": _framed_box_to_latex,
    "d": _brackets_to_latex,
    "eqArr": _equation_array_to_latex,
    "f": _fraction_to_latex,
    "fName": _function_name_to_latex,
    "func": _function_to_latex,
    "groupChr": _group_sign_to_latex,
    "lim": _limit_to_latex,
    "limLow": _limit_below_to_latex,
    "limUpp": _limit_above_to_latex,
    "m": _matrix_to_latex,
    "mr": _matrix_row_to_latex,
    "nary": _big_operator_to_latex,
    "phant": _phantom_to_latex,
    "r": _run_to_latex,
    "rad": _root_to_latex,
    "sPre": _scripts_before_to_latex,
    "sub": _subscript_to_latex,
    "sup": _superscript_to_latex,
}
