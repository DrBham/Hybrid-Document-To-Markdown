"""The data of charts and the texts of SmartArt diagrams, which are stored alike in Word, Excel and PowerPoint files.

Each function takes the root element of such a part, as lxml reads it. docx_structure, pptx_reader and worksheets
write the results.
"""
import re
from datetime import datetime, timedelta

from .docx_xml import chart_tag, diagram_tag, drawing_tag, math_tag, to_integer

# Charts -----------------------------------------------------------------------------------------------------

def chart_rows(root):
    """(title, table rows) from the values that a chart part stores; no rows when it stores none."""
    title = _chart_title(root)
    series = _read_series(root)
    if not series:
        return title, []
    if root.find(f".//{chart_tag('xVal')}") is not None:
        return title, _scatter_rows(series)
    categories = max((categories for _, categories, _, _ in series), key=len)
    indexes = sorted(set(categories).union(*(values for _, _, values, _ in series)))
    rows = [["Category"] + [name for name, *_ in series]]
    for index in indexes:
        rows.append([categories.get(index, str(index + 1))] + [values.get(index, "") for _, _, values, _ in series])
    return title, rows


def _scatter_rows(series):
    """The rows of a scatter or bubble chart, in which each series has its own x values."""
    has_sizes = any(sizes for *_, sizes in series)
    rows = [["Series", "X", "Y"] + ["Size"] * has_sizes]
    for name, x_values, y_values, sizes in series:
        for index in sorted(x_values.keys() | y_values.keys()):
            row = [name, x_values.get(index, ""), y_values.get(index, "")]
            rows.append(row + [sizes.get(index, "")] * has_sizes)
    return rows


def _chart_title(root):
    """The title of a chart, with the titles and units of its axes and the names of its trend lines in brackets."""
    notes = []
    for axis in root.iter(chart_tag("catAx"), chart_tag("dateAx"), chart_tag("valAx"), chart_tag("serAx")):
        notes.append(_read_title(axis.find(chart_tag("title"))))
        notes.append(_read_title(axis.find(f"{chart_tag('dispUnits')}/{chart_tag('dispUnitsLbl')}")))
    notes = [note for note in notes if note]
    trend_lines = dict.fromkeys(line.findtext(chart_tag("name")) or "" for line in root.iter(chart_tag("trendline")))
    notes += [f"trend line: {name.strip()}" for name in trend_lines if name.strip()]
    title = _read_title(root.find(f"{chart_tag('chart')}/{chart_tag('title')}"))
    if notes:
        title += (" " if title else "") + f"({'; '.join(notes)})"
    return title


def _read_title(node):
    """The text of a title in one line: typed, or taken from a cell."""
    if node is None:
        return ""
    text = "".join((entry.text or "") if entry.tag == drawing_tag("t") else " "
                   for entry in node.iter(drawing_tag("t"), drawing_tag("p"), drawing_tag("br")))
    return " ".join((text.strip() or node.findtext(f".//{chart_tag('v')}") or "").split())


def _read_series(root):
    """[(name, categories or x values, values, bubble sizes)] of a chart; the last three are {point index: text}."""
    series = []
    for node in root.iter(chart_tag("ser")):
        categories = _read_points(_find_first(node, "cat", "xVal"))
        values = _read_points(_find_first(node, "val", "yVal"))
        name_node = node.find(chart_tag("tx"))
        name = ""
        if name_node is not None:
            name = " ".join(_read_points(name_node).values()) or name_node.findtext(chart_tag("v")) or ""
        for index, label in _read_point_labels(node).items():
            if label != values.get(index):
                values[index] = f"{values[index]} ({label})" if values.get(index) else label
        if values or categories:
            name = name or f"Series {len(series) + 1}"
            series.append((name, categories, values, _read_points(node.find(chart_tag("bubbleSize")))))
    return series


def _find_first(node, *names):
    return next((child for child in (node.find(chart_tag(name)) for name in names) if child is not None), None)


def _read_points(node):
    """{point index: stored value}; categories with several levels are joined, the outer level first."""
    if node is None:
        return {}
    levels = node.findall(f".//{chart_tag('lvl')}") or [node]  # the innermost is first
    are_dates = "yy" in (node.findtext(f".//{chart_tag('formatCode')}") or "").lower()
    joined = {}
    for depth, level in enumerate(levels):
        values = {to_integer(point.get("idx")): _format_number(point.findtext(chart_tag("v")) or "", are_dates)
                  for point in level.iter(chart_tag("pt"))}
        if depth == 0:
            joined = values
            continue
        outer_label = ""  # it covers the points up to the next one
        for index in sorted(joined.keys() | values.keys()):
            outer_label = values.get(index, outer_label)
            joined[index] = " / ".join(filter(None, (outer_label, joined.get(index))))
    return joined


def _format_number(value, is_date=False):
    """A stored value as a reader expects it; any other text stays as it is."""
    try:
        number = float(value)
        if is_date:
            return (datetime(1899, 12, 30) + timedelta(days=number)).date().isoformat()
        return format(number, ".15g") if "." in value else value  # 0.30000000000000004 -> 0.3
    except (ValueError, OverflowError):
        return value


def _read_point_labels(series):
    """{point index: text} of the labels that somebody typed at the points of a series, or took from cells."""
    texts = {}
    for label in series.iterfind(f"{chart_tag('dLbls')}/{chart_tag('dLbl')}[{chart_tag('idx')}]"):
        path = f"{chart_tag('tx')}/{chart_tag('rich')}//{drawing_tag('r')}/{drawing_tag('t')}"
        typed = " ".join("".join(node.text or "" for node in label.iterfind(path)).split())
        if re.search(r"\w", typed):  # a lone separator between fields says nothing
            texts[to_integer(label.find(chart_tag("idx")).get("val"))] = typed
    cell_labels = series.find(".//{*}dlblRangeCache")
    if cell_labels is not None and _shows_cell_labels(series):
        for index, text in _read_points(cell_labels).items():
            texts[index] = " ".join(filter(None, (text, texts.get(index))))
    return texts


def _shows_cell_labels(series):
    return (any(node.get("val") not in {"0", "false"} for node in series.iter("{*}showDataLabelsRange"))
            or any(node.get("type") == "CELLRANGE" for node in series.iter(drawing_tag("fld"))))


def modern_chart(root):
    """(title, table rows) of a waterfall, treemap, funnel or other chart of Office 2016."""
    try:
        rows = modern_chart_rows(root)
    except (TypeError, ValueError):  # a point without its number
        rows = []
    names = [_read_modern_text(series.find("{*}tx")) for series in root.iter("{*}series")]
    if rows:  # every set of points has its labels first and its values last
        rows.insert(0, ["Category"] * (len(rows[0]) - 1) + [next(filter(None, names), "Value")])
    return _read_modern_text(root.find("{*}chart/{*}title")), rows


def modern_chart_rows(root):
    """The stored points of a waterfall, treemap, funnel or other chart of Office 2016, one row for each."""
    rows = []
    for data in root.iter("{*}data"):
        levels = [{int(point.get("idx")): point.text or "" for point in level.iter("{*}pt")}
                  for level in data.iter("{*}lvl")]
        rows += [[level.get(index, "") for level in levels] for index in sorted(set().union(*levels))]
    return rows


def _read_modern_text(node):
    return "" if node is None else _read_title(node) or " ".join((node.findtext(".//{*}v") or "").split())


# Diagrams ---------------------------------------------------------------------------------------------------

MAX_DIAGRAM_DEPTH = 20


def diagram_items(root):
    """(level, text) for each SmartArt node, in the order its outline shows them."""
    return _DiagramOutline(root).read()


class _DiagramOutline:
    """Walks through the nodes of a diagram, from the top of its outline down."""

    def __init__(self, root):
        self.text_by_node, self.root_nodes = {}, []
        self.arrow_texts = {}  # {arrow: text} of the texts at arrows that are not written yet
        for point in root.iter(diagram_tag("pt")):
            key, kind, text = point.get("modelId"), point.get("type", "node"), _diagram_point_text(point)
            if kind in {"node", "asst"}:
                self.text_by_node[key] = text
            elif kind == "doc":
                self.root_nodes.append(key)
            elif kind in {"parTrans", "sibTrans"} and text and not text.isdecimal():
                self.arrow_texts[key] = text
        self.children = {}  # {node: [(place among its siblings, child)]}
        self.arrows_by_node = {}  # {node: (arrow from its parent, arrow to its next sibling)}
        for link in root.iter(diagram_tag("cxn")):
            if link.get("type", "parOf") == "parOf":
                parent, child = link.get("srcId"), link.get("destId")
                self.children.setdefault(parent, []).append((to_integer(link.get("srcOrd")), child))
                self.arrows_by_node[child] = link.get("parTransId"), link.get("sibTransId")
        self.items, self.visited = [], set()

    def read(self):
        for node in self.root_nodes:
            self._visit(self._children_to_visit(node, 0))
        for node in self.text_by_node:  # those that hang on nothing
            self._visit([(0, node, None)])
        return self.items + [(0, text) for text in self.arrow_texts.values()]

    def _visit(self, waiting):
        """Add the items of nodes and of all below them; ``waiting`` has (level, node or None, arrow), the next last."""
        while waiting:
            level, node, arrow = waiting.pop()
            if arrow in self.arrow_texts:
                self.items.append((level, self.arrow_texts.pop(arrow)))
            if node in self.visited or node not in self.text_by_node:
                continue
            self.visited.add(node)
            text = self.text_by_node[node]
            if text:
                self.items.append((level, text))
            _, arrow_to_sibling = self.arrows_by_node.get(node, (None, None))
            waiting.append((level, None, arrow_to_sibling))
            waiting += self._children_to_visit(node, min(level + bool(text), MAX_DIAGRAM_DEPTH))

    def _children_to_visit(self, node, level):
        children = sorted(self.children.get(node, []), key=lambda entry: entry[0], reverse=True)
        return [(level, child, self.arrows_by_node[child][0]) for _, child in children]


def _diagram_point_text(point):
    """The text of a node in one line, with its equations."""
    lines = []
    for paragraph in point.iter(drawing_tag("p")):
        texts = paragraph.iter(drawing_tag("t"), drawing_tag("br"), math_tag("t"))
        lines.append("".join(" " if node.tag == drawing_tag("br") else node.text or "" for node in texts))
    return " ".join(" ".join(lines).split())
