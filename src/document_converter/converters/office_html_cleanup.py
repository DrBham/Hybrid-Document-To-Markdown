"""Cleans pages that Word, Excel, Outlook, LibreOffice or Google Docs wrote.

Their lists, notes, comments and code are only styles; here they become the HTML that HtmlConverter reads, so that the
Markdown equals the one that docx_structure writes for the same document.
"""
from collections import Counter
from html import escape
import re
from typing import NamedTuple

from .docx_structure import CODE_FONTS, CODE_LINE_PATTERN, COURIER_FONTS, PAGE_NUMBER_PATTERN
from .html_converter import (
    BLOCK_TAGS, HEADING_TAGS, HIDDEN_STYLE_PATTERN, SAFE_SCHEMES, BrowserLikeSoup, replace_with_token, is_merged_cell,
    url_scheme)

# The names of the places that the marks of notes link to, in Word, LibreOffice and Google Docs ("cmnt" is a comment).
_NOTE_ANCHOR_PATTERN = re.compile(r"_(?:ftn|edn)\d+|sd(?:foot|end)note\d+sym|(?:ftnt|cmnt)\d+")
# The level and the number of a list in the style "mso-list: l0 level1 lfo1".
_LIST_LEVEL_PATTERN = re.compile(r"level(\d)\s+lfo(\d+)")
_SYMBOL_FONT_PATTERN = re.compile(r"[\s\"']*(symbol|wingdings(?: [23])?|webdings)\b", re.I)
_EMPHASIS_TAGS = {"b": "strong", "strong": "strong", "i": "em", "em": "em"}
_EXCEL_COLUMN_COUNT = 16384  # of the widest worksheet
_COMMENT_LINK = "#_msocom_"  # with the number of the comment; the comment leads back to "#_msoanchor_1"
_PAGE_NUMBER_WARNING = "Page numbers in the table of contents were left out; entries link to their headings."


def _is_blank(node):
    """Whether an element has neither text nor pictures."""
    return not node.get_text().strip() and node.find("img") is None


def _next_element(node):
    """The element behind a node when only white space is between them."""
    node = node.next_sibling
    while node is not None and node.name is None and not node.strip():
        node = node.next_sibling
    return node


def _previous_element(node):
    """The element before a node when only white space is between them."""
    node = node.previous_sibling
    while node is not None and node.name is None and not node.strip():
        node = node.previous_sibling
    return node


def _remove_elements(nodes):
    """Take neighbours out with the white space before them, which every later search would pass again."""
    for node in nodes:
        before = node.previous_sibling
        if before is not None and before.name is None and not before.strip():
            before.extract()
        node.decompose()


def _read_span(node, name):
    """How many columns or rows an attribute names; 1 without a valid number."""
    value = str(node.get(name, ""))
    return int(value) if re.fullmatch("[1-9][0-9]{0,6}", value) else 1


def _first_match(pattern, class_names):
    """The match of the first class name that fits a pattern as a whole, or None."""
    return next(filter(None, (re.fullmatch(pattern, name) for name in class_names)), None)


def _parse_declarations(style):
    """The value of each property in a style: "color: red; margin: 0"."""
    pairs = (declaration.partition(":") for declaration in style.split(";"))
    return {name.strip().lower(): value.strip() for name, _, value in pairs}


def _looks_like_code(lines):
    """Whether no line is long and at least one has the signs of a programming language."""
    return max(map(len, lines)) <= 120 and any(map(CODE_LINE_PATTERN.search, lines))


class _ListEntry(NamedTuple):
    """A paragraph that belongs to a list, or a whole list of Google Docs, which holds the items of one level."""

    kind: str  # "bullet" or "ordered"; "ul" or "ol" for a list of Google Docs
    label: str | int  # such as "1." or "a)", empty for a bullet; the first number of a list of Google Docs
    level: int | float  # from 0; as a float the left margin in points, where the page does not name the level
    list_id: str
    node: object


class _OfficePage:
    """The steps that clean one page. Every step changes the soup."""

    def __init__(self, soup, preserved, options):
        self.soup = soup
        self.preserved = preserved  # finished contents by token, see html_converter.replace_with_token
        self.options = options
        self.warnings = []
        self.comment_lines = []
        self.styles_by_class = {}
        self.is_excel = any(str(node.get("content", "")).startswith(("Microsoft Excel", "Excel.Sheet"))
                            for node in soup("meta"))
        for style_sheet in soup("style"):
            for rule in style_sheet.get_text().split("}"):
                selectors, _, style = rule.rpartition("{")
                for name in re.findall(r"(?:^|,|\*/|\s)[a-z0-9]*\.([\w-]+)\s*(?=,|$)", selectors[-500:]):
                    self.styles_by_class.setdefault(name, {}).update(_parse_declarations(style))

    def read_style(self, node):
        """The styles of an element by its classes and its own style."""
        style = node.__dict__.get("office_style")
        if style is None:
            style = {}
            for name in node.get("class") or ():
                style.update(self.styles_by_class.get(name, ()))
            if node.get("style"):
                style.update(_parse_declarations(node["style"]))
            node.__dict__["office_style"] = style
        return style

    def clean(self):
        """Cleans the page and returns the warnings."""
        self.remove_hidden()
        self.convert_symbols()
        self.move_text_boxes()
        if self.is_excel:
            self.rebuild_sheets()
        self.collect_comments()
        self.convert_notes()
        self.write_comments()
        self.convert_paragraphs()
        self.mark_code()
        self.replace_tabs()
        self.convert_emphasis()
        self.keep_link_targets()
        self.tidy_tables()
        for text in [node for node in self.soup.descendants if node.name is None and not node]:  # find_all skips them
            text.extract()  # the writer takes an empty text for the edge of the paragraph and trims the words beside it
        return self.warnings

    def remove_hidden(self):
        """Removes hidden and deleted text, and the elements of Office that HTML does not know."""
        for node in self.soup("xml"):
            node.decompose()
        for node in self.soup.find_all(True):
            if node.decomposed:
                continue
            style, class_names = self.read_style(node), node.get("class") or ()
            is_hidden = style.get("mso-hide") == "all" or HIDDEN_STYLE_PATTERN.search(str(node.get("style", "")))
            if is_hidden and self.is_excel and node.name in {"span", "col"}:
                continue  # the end of a text wider than its cell; rebuild_sheets() reads the columns
            if is_hidden and not self.options.include_hidden and "msocomoff" not in class_names:
                if not _is_blank(node):
                    self.warnings.append("Hidden parts of the page were left out.")
                node.decompose()
            elif node.name == "del" and (node.get("datetime") or node.get("cite")) or "msoDel" in class_names:
                node.decompose()
                self.warnings.append("Tracked deletions were left out; the text is shown with all changes accepted.")
            elif node.name == "ins":
                node.name = "span"
            elif ":" in node.name:  # <o:p>, <st1:City>, <v:shape>
                if _is_blank(node):
                    node.decompose()
                else:
                    node.name = "span"

    def convert_symbols(self):
        """Symbol fonts show other characters than the page names."""
        from .legacy_word import symbol_character
        for node in self.soup(["span", "font"]):
            style = self.read_style(node)
            font = _SYMBOL_FONT_PATTERN.match(
                style.get("mso-symbol-font-family") or style.get("font-family") or node.get("face", ""))
            if not font:
                continue
            font_name = font[1].title()
            for text in [child for child in node.contents if child.name is None and child.strip()]:
                symbols = []
                for char in text:
                    if not char.isspace():
                        code = (char.encode("cp1252", "ignore") or b"\0")[0] or ord(char)
                        char = symbol_character(font_name, code) or char
                    symbols.append(char)
                text.replace_with("".join(symbols))

    def move_text_boxes(self):
        """Puts a text box behind the heading that holds it."""
        for box in self.soup("div", class_="shape"):
            heading = box.find_parent(HEADING_TAGS)
            if heading is None:
                continue
            frames = [node for node in box.parents
                      if node.name == "span" and self.read_style(node).get("mso-ignore") == "vglayout"]
            heading.insert_after(box.extract())
            if frames and _is_blank(frames[-1]):
                frames[-1].decompose()

    # Worksheets ------------------------------------------------------------------------------------------------------

    def rebuild_sheets(self):
        """Writes every cell of a worksheet on its own, as for an .xlsx file; Excel merges some only for the layout."""
        for table in [table for table in self.soup("table") if table.find_parent("table") is None]:
            self.move_sheet_pictures(table)
            self.rebuild_sheet(table)

    def move_sheet_pictures(self, table):
        """Puts the pictures and text boxes of a worksheet behind its table."""
        pictures = []
        for frame in [node for node in table("span") if "mso-ignore" in self.read_style(node)]:
            inner_table = frame.find("table")
            if self.read_style(frame)["mso-ignore"] == "vglayout":
                for node in frame.find_all(["img", "div"]):
                    is_text_box = "shape" in (node.get("class") or ()) and not _is_blank(node)
                    if node.name == "img" or is_text_box:
                        pictures.append(node.extract())
                frame.decompose()
            elif inner_table is not None and (cells := inner_table("td")):  # the cell under a picture
                inner_table.replace_with(*list(cells[-1].contents))
        for picture in pictures[::-1]:
            holder = self.soup.new_tag("div")
            holder.append(picture)
            table.insert_after(holder)

    def rebuild_sheet(self, table):
        """Writes the rows of a worksheet anew, without empty rows and columns at its edges."""
        rows, hidden_columns = self.read_grid(table)
        if rows is None:
            return
        filled_columns = [[column for column, cell in row.items() if not _is_blank(cell)] for row in rows]
        has_hidden_text = any(hidden_columns.intersection(columns) for columns in filled_columns)
        if has_hidden_text and not self.options.include_hidden:
            self.warnings.append("Hidden columns were skipped.")
            filled_columns = [[column for column in columns if column not in hidden_columns]
                              for columns in filled_columns]
        else:
            hidden_columns = set()
        while filled_columns and not filled_columns[-1]:
            filled_columns.pop()
        while filled_columns and not filled_columns[0]:
            del filled_columns[0], rows[0]
        edges = [column for columns in filled_columns for column in columns[:1] + columns[-1:]]
        shown_columns = []
        if edges:
            shown_columns = [column for column in range(min(edges), max(edges) + 1) if column not in hidden_columns]
        if len(filled_columns) * len(shown_columns) > max(20_000, 4 * sum(map(len, rows))):
            return  # one long row would make every other row as wide
        table.clear()
        for row, _ in zip(rows, filled_columns):  # the rows behind the last filled one are left out
            new_row = self.soup.new_tag("tr")
            for column in shown_columns:
                cell = row.get(column) or self.soup.new_tag("td")
                cell.name = "th" if row is rows[0] else "td"
                for name in ("colspan", "rowspan"):
                    cell.attrs.pop(name, None)
                new_row.append(cell)
            table.append(new_row)
        if not shown_columns:
            table.decompose()

    def find_hidden_columns(self, table):
        """The indexes of the columns that a worksheet hides."""
        hidden_columns, column = set(), 0
        for node in table("col"):
            span = min(_read_span(node, "span"), _EXCEL_COLUMN_COUNT - column)
            if HIDDEN_STYLE_PATTERN.search(str(node.get("style", ""))):
                hidden_columns.update(range(column, column + span))
            column += span
        return hidden_columns

    def read_grid(self, table):
        """The cells of each row by their column, and the hidden columns; None for a table that is too large."""
        hidden_columns = self.find_hidden_columns(table)
        rows, total_width = [], 0
        rows_left_by_column = {}  # how many more rows the cells above cover
        for row in [row for row in table("tr") if row.find_parent("table") is table]:
            cell_by_column, column = {}, 0
            for cell in row.find_all(["td", "th"], recursive=False):
                while rows_left_by_column.get(column, 0) > 0:
                    column += 1
                cell_by_column[column] = cell
                width = _read_span(cell, "colspan")
                total_width += width
                if total_width > self.options.max_cells:
                    return None, hidden_columns
                rows_left_by_column.update(dict.fromkeys(range(column, column + width), _read_span(cell, "rowspan")))
                column += width
                text, value = cell.get_text().strip(), str(cell.get("x:num", "")).strip()
                if re.fullmatch("#{2,}", text):
                    if value:
                        cell.string = value
                    else:
                        self.warnings.append('Some cells show only "####" because their column was too narrow when the '
                                             "page was saved. Widen the columns in Excel and save again.")
                elif str(cell.get("x:fmla", "")).startswith("="):
                    cell.insert(0, f"{cell['x:fmla']} → ")
            rows_left_by_column = {column: count - 1 for column, count in rows_left_by_column.items() if count > 1}
            rows.append(cell_by_column)
        return rows, hidden_columns

    # Comments and notes ----------------------------------------------------------------------------------------------

    def collect_comments(self):
        """Takes the comments of Word and Excel out of the page, each with the text it refers to."""
        quotes_by_number = self.find_commented_texts()
        for box in [node for node in self.soup("div") if self.read_style(node).get("mso-element") == "comment"]:
            author = number = ""
            for node in box(["a", "span"]):
                author = self.read_style(node).get("mso-comment-author", "").strip('"') or author
                if node.get("name", "").startswith("_msocom_"):
                    number = node["name"][len("_msocom_"):]
            for link in [link for link in box("a") if link.get("href", "").startswith("#_msoanchor_")]:
                link.decompose()
            text = " ".join(box.get_text(" ").split())
            quote = " ".join("".join(quotes_by_number.pop(number, ())).split())
            if text:
                origin = " ".join(filter(None, (f'On "{quote}"' if quote else "", f"({author})" if author else "")))
                self.comment_lines.append(f"{origin}: {text}" if origin else text)
            box.decompose()
        for link in self.soup("a"):
            if not link.decomposed and link.get("href", "").startswith(_COMMENT_LINK):
                link.decompose()
        for box in [node for node in self.soup("div") if self.read_style(node).get("mso-element") == "comment-list"]:
            if not box.decomposed and _is_blank(box):
                box.decompose()

    def find_commented_texts(self):
        """The texts that each comment refers to, by the number of the comment."""
        quotes_by_number = {}
        for link in self.soup("a"):
            number = self.read_style(link).get("mso-comment-reference", "").rpartition("_")[2]
            quoted_node = link
            cell = link.find_parent("td") if self.is_excel else None
            if cell is not None and link.get("href", "").startswith(_COMMENT_LINK):
                number, quoted_node = link["href"][len(_COMMENT_LINK):], cell
                next(other for other in cell("a") if other.get("href", "").endswith("_" + number)).extract()
            if number:
                quotes_by_number.setdefault(number, []).append(quoted_node.get_text())
        return quotes_by_number

    def write_comments(self):
        """Lists all comments at the end of the page."""
        if not self.comment_lines:
            return
        title, comment_list = self.soup.new_tag("h2"), self.soup.new_tag("ul")
        title.string = "Comments"
        for line in self.comment_lines:
            item = self.soup.new_tag("li")
            item.string = line
            comment_list.append(item)
        (self.soup.body or self.soup).extend([self.soup.new_tag("hr"), title, comment_list])
        self.warnings.append("Word comments are listed at the end with the text they refer to.")

    def convert_notes(self):
        """Lists footnotes and endnotes at the end, with links between each note and its marks in the text."""
        targets, marks_by_anchor = self.find_note_marks()
        note_counts = Counter(id(parent) for anchor in marks_by_anchor for parent in targets[anchor].parents)
        all_marks = [mark for marks in marks_by_anchor.values() for mark in marks]
        mark_parent_ids = {id(parent) for mark in all_marks for parent in mark.parents}

        def holds_only_one_note(box):
            return box is not None and note_counts[id(box)] <= 1 and id(box) not in mark_parent_ids

        end = self.soup.body or self.soup
        items, counts_by_kind = [], Counter()
        container_by_id = {}  # the elements that held the notes
        for anchor, marks in marks_by_anchor.items():
            target = targets[anchor]
            box = target.find_parent("div")
            if not holds_only_one_note(box):
                box = target.find_parent(["p", "li"])
            if not holds_only_one_note(box) or any(mark.decomposed for mark in marks):
                continue
            container_by_id[id(box.parent)] = box.parent
            texts = self.take_note_texts(target, box)
            if anchor.startswith("cmnt"):  # a comment of Google Docs
                comment = BrowserLikeSoup(" ".join(texts), "html.parser").get_text()
                self.comment_lines.append(" ".join(comment.split()))
                for mark in marks:
                    mark.decompose()
                continue
            kind = "endnote" if "edn" in anchor or "end" in anchor else "footnote"
            counts_by_kind[kind] += 1
            note_number = counts_by_kind[kind]
            items.append(_note_html(kind, note_number, texts))
            self.write_note_marks(marks, kind, note_number, len(items))
        for container in container_by_id.values():
            if container.name == "div" and not container.decomposed and _is_blank(container):
                container.decompose()
        if items:
            end.append(self.soup.new_tag("div"))
            replace_with_token(end.contents[-1], "<ol>" + "\n".join(items) + "\n</ol>", self.preserved)

    def find_note_marks(self):
        """The element at each anchor of a note, and the links in the text that lead to each anchor."""
        targets = {name: node for node in self.soup("a") for name in (node.get("name"), node.get("id"))
                   if name and _NOTE_ANCHOR_PATTERN.fullmatch(name)}
        marks_by_anchor = {}
        for link in self.soup("a", href=True):
            anchor = link["href"].strip()[1:]
            if anchor in targets and link is not targets[anchor]:
                marks_by_anchor.setdefault(anchor, []).append(link)
        return targets, marks_by_anchor

    def take_note_texts(self, target, box):
        """The HTML of each paragraph of a note, which is taken out of the page with the line above it."""
        rule = _previous_element(box)
        target.decompose()
        lines = (" ".join(line.split()) for line in self.inline_html(box).split("\n"))
        texts = [line for line in lines if line]
        box.decompose()
        if rule is not None and rule.name == "hr":
            rule.decompose()
        return texts

    def write_note_marks(self, marks, kind, note_number, list_number):
        """Writes the marks of a note as links; the note leads back to the first of them."""
        for index, mark in enumerate(marks):
            anchor = f' id="{kind}-ref-{note_number}"' if index == 0 else ""
            if mark.parent.name == "sup" and mark.parent.get_text(strip=True) == mark.get_text(strip=True):
                mark = mark.parent
            link = f'<a href="#{kind}-{note_number}"{anchor}>[{list_number}]</a>'
            replace_with_token(mark, f"<sup>{link}</sup>", self.preserved, inline=True)

    def inline_html(self, node):
        """Text of a note as safe HTML; a line for each of its blocks."""
        if node.name is None:
            return escape(re.sub(r"\s+", " ", node), quote=False)
        if node.name in {"script", "style"}:
            return ""
        if node.name == "img":
            return escape(f"[Picture not included: {node.get('alt') or 'no description'}]", quote=False)
        text = "".join(map(self.inline_html, node.contents))
        if node.name == "br" or node.name in BLOCK_TAGS:
            return f"\n{text}\n"
        if "\n" in text or not text.strip():
            return text
        if node.name in _EMPHASIS_TAGS or node.name in {"u", "s", "sub", "sup"}:
            tag = _EMPHASIS_TAGS.get(node.name, node.name)
            return f"<{tag}>{text}</{tag}>"
        if node.name == "a" and url_scheme(node.get("href", "")) in SAFE_SCHEMES:
            address = escape(re.sub(r"\s", "", node["href"]))
            return f'<a href="{address}">{text}</a>'
        return text

    # Paragraphs and lists --------------------------------------------------------------------------------------------

    def convert_paragraphs(self):
        """Marks titles and quotations, and makes paragraphs that only look like lists real lists."""
        list_entries = []  # of the list that the next paragraph may continue
        for node in self.soup(["p", "div", "ul", "ol", *HEADING_TAGS]):
            if node.decomposed or node.name == "div" and "mso-list" not in self.read_style(node):
                continue
            entry = self.convert_paragraph(node)
            if list_entries and (entry is None or _next_element(list_entries[-1].node) is not node):
                self.write_list(list_entries)
                list_entries = []
            if entry is not None and not _is_blank(node):
                list_entries.append(entry)
        if list_entries:
            self.write_list(list_entries)
        for item in self.soup("li"):
            paragraphs = item.find_all("p", recursive=False)
            if len(paragraphs) == 1 and _next_element(paragraphs[0]) in (None, item.find(["ul", "ol"])):
                paragraphs[0].unwrap()
        for node in self.soup("span"):
            if "mso-tab-count" in self.read_style(node):
                node.string = "\t"

    def convert_paragraph(self, node):
        """The _ListEntry of a paragraph or list, or None; a title becomes a heading, and a quotation a <blockquote>."""
        class_names = node.get("class") or ()
        contents_level = _first_match(r"MsoTo([cf])(\d?)", class_names)  # a table of contents or of figures
        if contents_level is None and node.name == "p" and self.remove_libreoffice_page_number(node):
            return _ListEntry("bullet", "", 0, "contents", node)
        if contents_level and node.name == "p":
            self.remove_page_number(node)
            return _ListEntry("bullet", "", int(contents_level[2] or 1) - 1, "contents", node)
        if node.name in {"ul", "ol"}:
            return self.read_google_list(node, class_names)
        entry = self.read_word_item(node, class_names)
        if node.name == "p" and entry is None and self.is_title(node, class_names):
            node.name = "h1"
        elif node.name == "p" and {"MsoQuote", "MsoIntenseQuote", "quotations"} & set(class_names):
            node.wrap(self.soup.new_tag("blockquote"))
        return entry

    def is_title(self, node, class_names):
        """Whether a paragraph has the style of a title and is as short as one."""
        if not {"MsoTitle", "title"} & set(class_names) or node.find_parent("table") is not None:
            return False
        text = " ".join(node.get_text().split())
        return 0 < len(text) <= 120 and len(text.split()) <= 12 and not text.endswith((".", ":", ";", ","))

    def read_word_item(self, node, class_names):
        """The _ListEntry of a paragraph, or None without a label; the label is taken out of the paragraph.

        In a heading or a table, where no list can stand, a number stays as text.
        """
        label_node, margin = self.find_label(node)
        if label_node is None:
            return None
        label = " ".join(label_node.get_text().split())
        is_bullet = not any(map(str.isalnum, label)) or label == "o"  # Word draws a hollow bullet with this letter
        if node.name in HEADING_TAGS or node.find_parent("table") is not None:
            label_node.replace_with("" if is_bullet else label + " ")
            return None
        label_node.decompose()
        list_level = _LIST_LEVEL_PATTERN.search(self.read_style(node).get("mso-list", ""))
        if margin is not None:
            level = margin
        else:
            level = max(0, int(list_level[1]) - 1) if list_level else 0
        class_level = _first_match(r"MsoList(?:Bullet|Number)([2-5])(?:CxSp\w+)?", class_names)
        if class_level and not level:
            level = int(class_level[1]) - 1
        return _ListEntry("bullet" if is_bullet else "ordered", "" if is_bullet else label, level,
                          list_level[2] if list_level else "", node)

    def find_label(self, node):
        """The element with the label of a list item, and the left margin in points where only that tells the level.

        Both are None for a paragraph without a label.
        """
        label_node = next((span for span in node("span")
                           if self.read_style(span).get("mso-list", "").lower() == "ignore"), None)
        if label_node is not None:
            return label_node, None
        # "Web page, filtered" keeps only the small gap behind the label.
        gap = next((span for span in node("span")
                    if self.read_style(span).get("font", "").startswith("7.0pt") and _is_blank(span)), None)
        if gap is None:
            return None, None
        label_node = next(parent for parent in [gap, *gap.parents] if parent.parent is node)
        stands_alone = _next_element(label_node) is None and label_node.next_sibling is None
        has_text_behind_gap = gap.next_sibling is not None and gap.next_sibling.get_text().strip()
        if stands_alone or label_node.get_text().strip() == "" or has_text_behind_gap:
            return None, None
        margin = re.match(r"([\d.]+)(pt|cm|in)?", self.read_style(node).get("margin-left", "0"))
        if not margin:
            return label_node, 0.0
        return label_node, float(margin[1]) * {"cm": 28.35, "in": 72}.get(margin[2], 1)

    def read_google_list(self, node, class_names):
        """The _ListEntry of a list of Google Docs, or None for any other list.

        Google Docs writes each level of a list as a list of its own; its class ends with the level.
        """
        list_class = _first_match(r"lst-(kix_\w+)-(\d)", class_names)
        if list_class is None or node.find_parent(["li", "table"]) is not None:
            return None
        start = str(node.get("start", "1"))
        first_number = int(start) if re.fullmatch("[0-9]{1,8}", start) else 1
        return _ListEntry(node.name, first_number, int(list_class[2]), list_class[1], node)

    def remove_page_number(self, node):
        """Takes the page number out of an entry in a table of contents, with the tab or the dots before it."""
        tabs = [span for span in node("span") if "mso-tab-count" in self.read_style(span)]
        if not tabs:  # "Web page, filtered" writes the dots as text
            dots_and_number = re.search(r"\s*\.{4,}\s*(?:\d+|[ivxlc]+)\s*$", node.get_text()[-400:])
            if dots_and_number:
                remaining_length = len(node.get_text()) - len(dots_and_number[0])
                for text in node.find_all(string=True):
                    text.replace_with(text[:remaining_length])
                    remaining_length = max(0, remaining_length - len(text))
            return
        last_tab = tabs[-1]
        texts_behind, text = [], last_tab.next_element
        while text is not None and node in text.parents:
            if text.name is None and last_tab not in text.parents:
                texts_behind.append(text)
            text = text.next_element
        if PAGE_NUMBER_PATTERN.fullmatch("".join(texts_behind).strip()):
            for text in [*texts_behind, last_tab]:
                text.extract()
            self.warnings.append(_PAGE_NUMBER_WARNING)

    def remove_libreoffice_page_number(self, node):
        """Takes out the page number that LibreOffice writes behind a tab in an entry of a table of contents.

        Returns whether the paragraph is such an entry: nothing but a link to a heading.
        """
        link = node.find("a", href=True)
        if link is None or not link["href"].startswith("#__RefHeading"):
            return False
        last_texts = link.find_all(string=True)[-1:]
        title, _, page_number = (last_texts[0] if last_texts else "").rpartition("\t")
        if not title or not PAGE_NUMBER_PATTERN.fullmatch(page_number.strip()) \
                or link.get_text().strip() != node.get_text().strip():
            return False
        last_texts[0].replace_with(title)
        self.warnings.append(_PAGE_NUMBER_WARNING)
        return True

    def write_list(self, entries):
        """Writes neighbouring list entries as one list with its levels."""
        from .legacy_word import list_to_html
        margins = sorted({entry.level for entry in entries if isinstance(entry.level, float)})
        items = []
        for kind, label, level, list_id, node in entries:
            if isinstance(level, float):
                level = min(margins.index(level), 8)
            if node.name == "p" or node.name == "div":
                items.append((kind, label, level, list_id, node.decode_contents()))
                continue
            for index, item in enumerate(node.find_all("li", recursive=False)):  # a list of Google Docs
                item_kind, item_label = ("ordered", f"{label + index}.") if kind == "ol" else ("bullet", "")
                items.append((item_kind, item_label, level, list_id, item.decode_contents()))
        first_node = entries[0].node
        for node in list(BrowserLikeSoup(list_to_html(items), "html.parser").contents):
            first_node.insert_before(node.extract())
        _remove_elements([entry.node for entry in entries])

    # Code and emphasis -----------------------------------------------------------------------------------------------

    def font_name(self, text, outer):
        """The font of a text in lower case, by the elements around it up to ``outer``; "" where none names a font."""
        for node in text.parents:
            family = self.read_style(node).get("font-family") or node.get("face")
            if family:
                return family.split(",")[0].strip(" \"'").lower()
            if node is outer:
                return ""
        return ""

    def mark_code(self):
        """Marks code by its font, under the rules of docx_structure._mark_code."""
        self.join_code_lines()
        fonts_by_id, code_paragraphs = {}, {}  # by the id of the paragraph
        for node in self.soup("p"):
            texts = [text for text in node.find_all(string=True) if text.strip()]
            if not texts:
                continue
            fonts = fonts_by_id[id(node)] = {self.font_name(text, node) for text in texts}
            if fonts <= CODE_FONTS and "MsoPlainText" not in (node.get("class") or ()):
                code_paragraphs[id(node)] = node
        has_code = code_paragraphs or any(fonts & CODE_FONTS for fonts in fonts_by_id.values())
        if not has_code or 2 * len(code_paragraphs) > len(fonts_by_id):
            return  # a document typed in Courier is not all code
        self.mark_inline_code(fonts_by_id, code_paragraphs)
        self.mark_code_blocks(fonts_by_id, code_paragraphs)

    def join_code_lines(self):
        """Joins the <pre> elements of one code block; Word writes one for each line."""
        for node in self.soup("pre"):
            lines = [node]
            while not node.decomposed and (after := _next_element(lines[-1])) is not None \
                    and after.name == "pre" and "class" not in after.attrs:
                lines.append(after)
            for line in lines[1:]:
                node.append("\n")
                node.extend(list(line.contents))
            _remove_elements(lines[1:])

    def mark_inline_code(self, fonts_by_id, code_paragraphs):
        """Makes short texts in a code font inside other paragraphs <code>."""
        for node in self.soup(["span", "font"]):
            paragraph = node.find_parent("p")
            if paragraph is None or id(paragraph) in code_paragraphs \
                    or node.find(["br", "img", "a", "code", *BLOCK_TAGS]) or node.find_parent("code") \
                    or not fonts_by_id.get(id(paragraph), set()) & CODE_FONTS:
                continue
            text = node.get_text()
            if text.strip() and len(text) <= 120 and all(
                    self.font_name(part, node) in CODE_FONTS for part in node.find_all(string=True) if part.strip()):
                node.name, node.string = "code", text

    def mark_code_blocks(self, fonts_by_id, code_paragraphs):
        """Makes neighbouring paragraphs in a code font one <pre>."""
        done_ids = set()
        for node in code_paragraphs.values():
            if id(node) in done_ids or node.find_parent(["li", "table"]) is not None or node.find("img"):
                continue
            block = [node]
            while (after := _next_element(block[-1])) is not None and id(after) in code_paragraphs \
                    and not after.find("img"):
                block.append(after)
            done_ids.update(map(id, block))
            for line_break in (line_break for paragraph in block for line_break in paragraph("br")):
                line_break.replace_with("\0")  # tells it from the line breaks of the source
            texts = [re.sub(r"[ \t]*[\r\n]+[ \t]*", " ", paragraph.get_text()).replace("\xa0", " ").replace("\0", "\n")
                     for paragraph in block]
            lines = [line for text in texts for line in text.split("\n")]
            is_courier = any(fonts_by_id[id(paragraph)] & COURIER_FONTS for paragraph in block)
            if is_courier and not _looks_like_code(lines):  # letters are typed in Courier too
                for paragraph in block:
                    for text in paragraph.find_all(string=re.compile("\0")):
                        text.replace_with(self.soup.new_tag("br"))
                continue
            node.name, node.string = "pre", "\n".join(texts)
            _remove_elements(block[1:])

    # Tabs ------------------------------------------------------------------------------------------------------------

    def replace_tabs(self):
        """Makes lines with the same three or more columns a table, and any other tab a space or a visible gap.

        The rules are those of docx_structure._replace_tabs.
        """
        tables, last_row = [], None  # a table is its layout and its rows: (paragraph, contents of each column)
        for paragraph in self.soup(["p", "li", *HEADING_TAGS]):
            tab_by_text_id = {id(span.contents[0]): span for span in paragraph("span")
                              if "mso-tab-count" in self.read_style(span) and span.string == "\t"}
            if not tab_by_text_id:
                continue
            can_be_row = paragraph.name == "p" and paragraph.find_parent(["table", "li"]) is None
            columns = self.split_into_columns(paragraph, tab_by_text_id.values()) if can_be_row else None
            if columns:
                layout = len(columns), self.read_style(paragraph).get("tab-stops")
                if not tables or layout != tables[-1][0] or _next_element(last_row) is not paragraph:
                    tables.append((layout, []))
                tables[-1][1].append((paragraph, columns))
                last_row = paragraph
            self.write_gaps(paragraph, tab_by_text_id)
        for _, rows in tables:
            if len(rows) > 1:
                self.write_tabbed_table(rows)

    def write_gaps(self, paragraph, tab_by_text_id):
        """Writes an em space for each tab between two columns, and a space for any other."""
        text_before, texts = "", list(paragraph.find_all(string=True))
        for index, text in enumerate(texts):
            if id(text) not in tab_by_text_id:
                text_before = (text_before + text)[-200:]
                continue
            text_behind = next((other.strip() for other in texts[index + 1:index + 50] if other.strip()), "")
            # "1.", "a)", "Name:" and a bullet stand beside their text; words apart from words are columns.
            belongs_together = (
                paragraph.name in HEADING_TAGS or not text_before.strip() or text_behind[:1] in ":;,.)"
                or re.search(r"[^\w\s\"'\u201d%]$|^[\d.]+$", text_before.strip()))
            if not text_behind or text_before[-1:] in {" ", "\u2003"}:
                gap = ""
            else:
                gap = " " if belongs_together else "\u2003"
            tab_by_text_id[id(text)].string = gap
            text_before += gap

    def write_tabbed_table(self, rows):
        """Puts a table in place of paragraphs whose tabs part them into the same columns."""
        table = self.soup.new_tag("table")
        first_paragraph, _ = rows[0]
        first_paragraph.insert_before(table)
        for _, columns in rows:
            row = self.soup.new_tag("tr")
            table.append(row)
            for column in columns:
                cell = self.soup.new_tag("td")
                cell.extend(column)
                row.append(cell)
        _remove_elements([paragraph for paragraph, _ in rows])

    def split_into_columns(self, paragraph, tabs):
        """The contents of each column of a line, or None when it is not a row."""
        if paragraph.find(["br", "img"]):
            return None
        if all(tab.parent is paragraph for tab in tabs):
            columns, tab_ids = [[]], {id(tab) for tab in tabs}
            for node in paragraph.contents:
                if id(node) not in tab_ids:
                    columns[-1].append(node)
                elif any(part.get_text().strip() for part in columns[-1]):  # two tabs in a row are one gap
                    columns.append([])
        elif paragraph.find(["a", "b", "strong", "i", "em", "sup", "sub"]) is None:
            columns = [[part.strip()] for part in paragraph.get_text().split("\t") if part.strip()]
        else:
            return None
        texts = ["".join(part if isinstance(part, str) else part.get_text() for part in column).strip()
                 for column in columns]
        if len(columns) < 3 or any(len(text) > 60 or not re.search(r"\w", text) for text in texts):
            return None
        if re.fullmatch(r"\(?[\w.]{1,8}[.)]", texts[0]):  # a typed label: an item, not a row
            return None
        return columns

    def convert_emphasis(self):
        """Writes bold, italic, struck and raised text as tags, also where only a style names the effect."""
        for node in self.soup(["span", *_EMPHASIS_TAGS]):
            style = self.read_style(node)
            if node.name in _EMPHASIS_TAGS:
                tag = _EMPHASIS_TAGS[node.name]
                if tag == "strong":
                    is_switched_off = re.match(r"normal|[1-5]00", style.get("font-weight", ""))
                else:
                    is_switched_off = style.get("font-style", "") == "normal"
                node.name = "span" if is_switched_off else tag  # Google Docs puts all that it copies into such a <b>
                continue
            tags = self.find_effect_tags(node, style)
            if not tags or not node.get_text().strip() or node.find(BLOCK_TAGS) or node.find_parent(["pre", "code"]):
                continue
            node.name = tags[0]
            for tag in tags[1:]:
                inner_node = self.soup.new_tag(tag)
                inner_node.extend(list(node.contents))
                node.append(inner_node)
        for node in self.soup(["span", "font"]):
            if len(node.parent.contents) < 2000:  # each takes a search through its neighbours
                node.unwrap()
        for node in self.soup(["strong", "em", "s", "code"]):  # one mark for neighbours that share it
            before = node.previous_sibling
            if before is not None and before.name == node.name and node.find_parent("pre") is None:
                before.extend(list(node.contents))
                node.extract()

    def find_effect_tags(self, node, style):
        """The tags for the effects that the style of a <span> adds to those of the elements around it."""
        tags = []
        if re.match(r"bold|[6-9]00", style.get("font-weight", "")) \
                and node.find_parent(["strong", *HEADING_TAGS]) is None:
            tags.append("strong")
        if style.get("font-style", "") == "italic" and node.find_parent("em") is None:
            tags.append("em")
        if "line-through" in style.get("text-decoration", "") and node.find_parent(["s", "del"]) is None:
            tags.append("s")
        if style.get("vertical-align") == "super":
            tags.append("sup")
        if style.get("vertical-align") == "sub":
            tags.append("sub")
        return tags

    # Links and tables ------------------------------------------------------------------------------------------------

    def keep_link_targets(self):
        """Keeps the places that links of the page point to."""
        wanted_names = {link["href"].strip()[1:] for link in self.soup("a", href=True)
                        if link["href"].strip().startswith("#")}
        for node in self.soup(["a", *HEADING_TAGS]):
            name = node.get("name") or node.get("id")
            if name and name in wanted_names and node.find_parent(["pre", "code"]) is None:
                wanted_names.discard(name)
                anchor = self.soup.new_tag("a")
                if node.name == "a":
                    node.insert_before(anchor)
                else:
                    node.insert(0, anchor)
                anchor_id = escape(re.sub(r"\s", "", name))
                replace_with_token(anchor, f'<a id="{anchor_id}"></a>', self.preserved, inline=True)

    def tidy_tables(self):
        """Marks tables with visible lines as data, and takes needless paragraphs and white space out of cells."""
        data_table_ids = self.mark_data_tables()
        for node in self.soup(["table", "thead", "tbody", "tfoot", "tr", "td", "th"]):
            is_cell = node.name in {"td", "th"}
            if node.name == "thead":
                for cell in node("td"):
                    cell.name = "th"
            for child in [child for child in node.contents if child.name is None and not child.strip()]:
                if not is_cell or {getattr(child.previous_sibling, "name", None),
                                   getattr(child.next_sibling, "name", None)} <= {None, "p", "table"}:
                    child.extract()
            if is_cell and node.find("table", recursive=False) and node.contents[-1].name == "p" \
                    and _is_blank(node.contents[-1]):
                node.contents[-1].extract()  # Word needs a paragraph behind an inner table
            if is_cell and len(node.contents) == 1 and node.contents[0].name == "p" \
                    and id(node.find_parent("table")) in data_table_ids:
                node.contents[0].unwrap()

    def mark_data_tables(self):
        """Gives tables with data their role and a header row, and returns their ids; any other may only place text."""
        data_table_ids = set()
        for table in self.soup("table"):
            outer_table = table.find_parent("table")
            if str(table.get("border") or "0") != "0" and len(table(["td", "th"], limit=2)) > 1:
                table["role"] = "table"
            if "role" in table.attrs or id(outer_table) in data_table_ids \
                    or outer_table is None and table.find("table") is None:
                data_table_ids.add(id(table))
            first_row = table.find("tr")
            if id(table) in data_table_ids and first_row is not None and table.find("table") is None \
                    and table.find("th") is None and not any(map(is_merged_cell, table("td"))):
                for cell in first_row("td"):
                    cell.name = "th"
        return data_table_ids


def _note_html(kind, note_number, texts):
    """The list item of a note, with a link back to its first mark."""
    back_link = f' <a href="#{kind}-ref-{note_number}">↑</a>'
    if len(texts) == 1:
        content = f" {texts[0]}{back_link}"
    else:
        content = "".join(f"<p>{text}</p>" for text in texts[:-1]) + f"<p>{''.join(texts[-1:])}{back_link}</p>"
    return f'<li id="{kind}-{note_number}">{content}</li>'


def tidy_office_page(soup, preserved, options):
    """Cleans the soup of a page from an office program and returns the warnings.

    ``preserved`` receives the finished notes and link targets by their tokens, see html_converter.replace_with_token.
    """
    return _OfficePage(soup, preserved, options).clean()
