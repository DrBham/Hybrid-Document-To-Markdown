"""Clean pages that Word, Excel, Outlook, LibreOffice or Google Docs wrote.

Their lists, notes, comments and code are only styles; here they become the HTML that HtmlConverter reads,
written as docx_structure writes the same document.
"""
from collections import Counter
from html import escape
import re

from .docx_structure import CODE_FONTS, CODE_LINE_PATTERN, COURIER_FONTS, PAGE_NUMBER_PATTERN
from .html_converter import BLOCK_TAGS, HEADING_TAGS, HIDDEN_STYLE_PATTERN, SAFE_SCHEMES, BrowserLikeSoup, replace_with_token, cell_spans, url_scheme

_NOTE = re.compile(r"_(?:ftn|edn)\d+|sd(?:foot|end)note\d+sym|(?:ftnt|cmnt)\d+")
_LIST = re.compile(r"level(\d)\s+lfo(\d+)")
_SYMBOL_FONT = re.compile(r"[\s\"']*(symbol|wingdings(?: [23])?|webdings)\b", re.I)
_EMPHASIS = {"b": "strong", "strong": "strong", "i": "em", "em": "em"}


def _blank(node):
    return not node.get_text().strip() and node.find("img") is None


def _next(node):
    """The element behind a node when only white space is between them."""
    node = node.next_sibling
    while node is not None and node.name is None and not node.strip():
        node = node.next_sibling
    return node


def _remove(nodes):
    """Take neighbours out with the white space before them, which every later search would pass again."""
    for node in nodes:
        before = node.previous_sibling
        if before is not None and before.name is None and not before.strip():
            before.extract()
        node.decompose()


def _count(node, name):
    value = str(node.get(name, ""))
    return int(value) if re.fullmatch("[1-9][0-9]{0,6}", value) else 1


class _OfficePage:
    def __init__(self, soup, preserved, options):
        self.soup, self.preserved, self.options, self.warnings, self.classes = soup, preserved, options, [], {}
        self.excel = any(str(node.get("content", "")).startswith(("Microsoft Excel", "Excel.Sheet")) for node in soup("meta"))
        for sheet in soup("style"):
            for rule in sheet.get_text().split("}"):
                selectors, _, look = rule.rpartition("{")
                for name in re.findall(r"(?:^|,|\*/|\s)[a-z0-9]*\.([\w-]+)\s*(?=,|$)", selectors[-500:]):
                    self.classes.setdefault(name, {}).update(self.declarations(look))

    @staticmethod
    def declarations(style):
        pairs = (declaration.partition(":") for declaration in style.split(";"))
        return {name.strip().lower(): value.strip() for name, _, value in pairs}

    def look(self, node):
        """The styles of an element by its classes and its own style."""
        known = node.__dict__.get("office_look")
        if known is None:
            known = {}
            for name in node.get("class") or ():
                known.update(self.classes.get(name, ()))
            if node.get("style"):
                known.update(self.declarations(node["style"]))
            node.__dict__["office_look"] = known
        return known

    def tidy(self):
        self.drop_what_word_hides()
        self.symbols()
        self.boxes()
        if self.excel:
            self.sheets()
        self.comments()
        self.notes()
        self.paragraphs()
        self.code()
        self.tabs()
        self.emphasis()
        self.links()
        self.tables()
        for text in [node for node in self.soup.descendants if node.name is None and not node]:  # find_all skips them
            text.extract()  # the writer takes an empty text for the edge of the paragraph and trims the words beside it
        return self.warnings

    def drop_what_word_hides(self):
        for node in self.soup("xml"):
            node.decompose()
        for node in self.soup.find_all(True):
            if node.decomposed:
                continue
            look, names = self.look(node), node.get("class") or ()
            hidden = look.get("mso-hide") == "all" or HIDDEN_STYLE_PATTERN.search(str(node.get("style", "")))
            if hidden and self.excel and node.name in {"span", "col"}:
                continue  # the end of a text wider than its cell; sheets() reads the columns
            if hidden and not self.options.include_hidden and "msocomoff" not in names:
                if not _blank(node):
                    self.warnings.append("Hidden parts of the page were left out.")
                node.decompose()
            elif node.name == "del" and (node.get("datetime") or node.get("cite")) or "msoDel" in names:
                node.decompose()
                self.warnings.append("Tracked deletions were left out; the text is shown with all changes accepted.")
            elif node.name == "ins":
                node.name = "span"
            elif ":" in node.name:  # <o:p>, <st1:City>, <v:shape>
                if _blank(node):
                    node.decompose()
                else:
                    node.name = "span"

    def symbols(self):
        """Symbol fonts show other characters than the page names."""
        from .legacy_word import symbol_character
        for node in self.soup(["span", "font"]):
            look = self.look(node)
            font = _SYMBOL_FONT.match(look.get("mso-symbol-font-family") or look.get("font-family") or node.get("face", ""))
            for text in [text for text in node.contents if text.name is None and text.strip()] if font else ():
                text.replace_with("".join(char if char.isspace() else symbol_character(
                    font[1].title(), (char.encode("cp1252", "ignore") or b"\0")[0] or ord(char)) or char for char in text))

    def boxes(self):
        """A text box stands behind the heading it hangs on, not in it."""
        for box in self.soup("div", class_="shape"):
            holder = box.find_parent(HEADING_TAGS)
            if holder is None:
                continue
            frame = [node for node in box.parents if node.name == "span" and self.look(node).get("mso-ignore") == "vglayout"]
            holder.insert_after(box.extract())
            if frame and _blank(frame[-1]):
                frame[-1].decompose()

    def sheets(self):
        """Worksheets as the .xlsx path writes them: every cell on its own, without the merges Excel adds for the layout."""
        for table in [table for table in self.soup("table") if table.find_parent("table") is None]:
            pictures = []
            for frame in [node for node in table("span") if "mso-ignore" in self.look(node)]:
                inner = frame.find("table")
                if self.look(frame)["mso-ignore"] == "vglayout":
                    pictures += [node.extract() for node in frame.find_all(["img", "div"]) if node.name == "img" or
                                 "shape" in (node.get("class") or ()) and not _blank(node)]
                    frame.decompose()
                elif inner is not None and (cells := inner("td")):  # the cell under a picture
                    inner.replace_with(*list(cells[-1].contents))
            for picture in pictures[::-1]:
                holder = self.soup.new_tag("div")
                holder.append(picture)
                table.insert_after(holder)
            rows, hidden = self.grid(table)
            if rows is None:
                continue
            shown = [[number for number, cell in row.items() if not _blank(cell)] for row in rows]
            if any(hidden.intersection(numbers) for numbers in shown) and not self.options.include_hidden:
                self.warnings.append("Hidden columns were skipped.")
                shown = [[number for number in numbers if number not in hidden] for numbers in shown]
            else:
                hidden = set()
            while shown and not shown[-1]:
                shown.pop()
            while shown and not shown[0]:
                del shown[0], rows[0]
            edges = [number for numbers in shown for number in numbers[:1] + numbers[-1:]]
            columns = [number for number in range(min(edges), max(edges) + 1) if number not in hidden] if edges else []
            if len(shown) * len(columns) > max(20_000, 4 * sum(map(len, rows))):
                continue  # one long row would make every other row as wide
            table.clear()
            for row, _ in zip(rows, shown):
                line = self.soup.new_tag("tr")
                for number in columns:
                    cell = row.get(number) or self.soup.new_tag("td")
                    cell.name = "th" if row is rows[0] else "td"
                    for name in ("colspan", "rowspan"):
                        cell.attrs.pop(name, None)
                    line.append(cell)
                table.append(line)
            if not columns:
                table.decompose()

    def grid(self, table):
        """The cells of each row by their column, and the hidden columns; None for a table that is too large."""
        hidden, place = set(), 0
        for column in table("col"):
            span = min(_count(column, "span"), 16384 - place)
            if HIDDEN_STYLE_PATTERN.search(str(column.get("style", ""))):
                hidden.update(range(place, place + span))
            place += span
        rows, below, total = [], {}, 0
        for row in [row for row in table("tr") if row.find_parent("table") is table]:
            cells, place = {}, 0
            for cell in row.find_all(["td", "th"], recursive=False):
                while below.get(place, 0) > 0:
                    place += 1
                cells[place] = cell
                width = _count(cell, "colspan")
                total += width
                if total > self.options.max_cells:
                    return None, hidden
                below.update(dict.fromkeys(range(place, place + width), _count(cell, "rowspan")))
                place += width
                text, value = cell.get_text().strip(), str(cell.get("x:num", "")).strip()
                if re.fullmatch("#{2,}", text):
                    if value:
                        cell.string = value
                    else:
                        self.warnings.append('Some cells show only "####" because their column was too narrow when the page was '
                                             "saved. Widen the columns in Excel and save again.")
                elif str(cell.get("x:fmla", "")).startswith("="):
                    cell.insert(0, f"{cell['x:fmla']} → ")
            below = {number: count - 1 for number, count in below.items() if count > 1}
            rows.append(cells)
        return rows, hidden

    def comments(self):
        quotes, lines = {}, []
        for node in self.soup("a"):
            number = self.look(node).get("mso-comment-reference", "").rpartition("_")[2]
            cell = node.find_parent("td") if self.excel else None
            if cell is not None and node.get("href", "").startswith("#_msocom_"):
                number, node = node["href"][len("#_msocom_"):], cell
                next(link for link in cell("a") if link.get("href", "").endswith("_" + number)).extract()
            if number:
                quotes.setdefault(number, []).append(node.get_text())
        for box in [node for node in self.soup("div") if self.look(node).get("mso-element") == "comment"]:
            author = number = ""
            for node in box(["a", "span"]):
                author = self.look(node).get("mso-comment-author", "").strip('"') or author
                if node.get("name", "").startswith("_msocom_"):
                    number = node["name"][len("_msocom_"):]
            for node in [node for node in box("a") if node.get("href", "").startswith("#_msoanchor_")]:
                node.decompose()
            text, quote = " ".join(box.get_text(" ").split()), " ".join("".join(quotes.pop(number, ())).split())
            if text:
                place = " ".join(filter(None, (f'On "{quote}"' if quote else "", f"({author})" if author else "")))
                lines.append(f"{place}: {text}" if place else text)
            box.decompose()
        for node in self.soup("a"):
            if not node.decomposed and node.get("href", "").startswith("#_msocom_"):
                node.decompose()
        for node in [node for node in self.soup("div") if self.look(node).get("mso-element") == "comment-list"]:
            if not node.decomposed and _blank(node):
                node.decompose()
        self.comment_lines = lines

    def notes(self):
        targets = {name: node for node in self.soup("a") for name in (node.get("name"), node.get("id")) if name and _NOTE.fullmatch(name)}
        calls = {}
        for node in self.soup("a", href=True):
            key = node["href"].strip()[1:]
            if key in targets and node is not targets[key]:
                calls.setdefault(key, []).append(node)
        inside = Counter(id(parent) for key in calls for parent in targets[key].parents)
        called = {id(parent) for nodes in calls.values() for node in nodes for parent in node.parents}
        end, items, numbers = self.soup.body or self.soup, [], Counter()
        holders = {}
        for key, nodes in calls.items():
            target = targets[key]
            box = target.find_parent("div")
            if box is None or inside[id(box)] > 1 or id(box) in called:
                box = target.find_parent(["p", "li"])
            if box is None or inside[id(box)] > 1 or id(box) in called or any(node.decomposed for node in nodes):
                continue
            around = box.parent
            rule = box.previous_sibling
            while rule is not None and rule.name is None and not rule.strip():
                rule = rule.previous_sibling
            target.decompose()
            texts = [text for text in (" ".join(text.split()) for text in self.inline(box).split("\n")) if text]
            box.decompose()
            if rule is not None and rule.name == "hr":
                rule.decompose()
            holders[id(around)] = around
            if key.startswith("cmnt"):
                self.comment_lines.append(" ".join(BrowserLikeSoup(" ".join(texts), "html.parser").get_text().split()))
                for node in nodes:
                    node.decompose()
                continue
            kind = "endnote" if "edn" in key or "end" in key else "footnote"
            numbers[kind] += 1
            name, back = f"{kind}-{numbers[kind]}", f' <a href="#{kind}-ref-{numbers[kind]}">↑</a>'
            body = f" {texts[0]}{back}" if len(texts) == 1 else "".join(f"<p>{text}</p>" for text in texts[:-1]) + \
                f"<p>{''.join(texts[-1:])}{back}</p>"
            items.append(f'<li id="{name}">{body}</li>')
            for index, node in enumerate(nodes):
                place = f' id="{kind}-ref-{numbers[kind]}"' if index == 0 else ""
                if node.parent.name == "sup" and node.parent.get_text(strip=True) == node.get_text(strip=True):
                    node = node.parent
                replace_with_token(node, f'<sup><a href="#{name}"{place}>[{len(items)}]</a></sup>', self.preserved, inline=True)
        for around in holders.values():
            if around.name == "div" and not around.decomposed and _blank(around):
                around.decompose()
        if items:
            end.append(self.soup.new_tag("div"))
            replace_with_token(end.contents[-1], "<ol>" + "\n".join(items) + "\n</ol>", self.preserved)
        if self.comment_lines:
            title, lines = self.soup.new_tag("h2"), self.soup.new_tag("ul")
            title.string = "Comments"
            for line in self.comment_lines:
                item = self.soup.new_tag("li")
                item.string = line
                lines.append(item)
            end.extend([self.soup.new_tag("hr"), title, lines])
            self.warnings.append("Word comments are listed at the end with the text they refer to.")

    def inline(self, node):
        """Text of a note as safe HTML; a line for each of its blocks."""
        if node.name is None:
            return escape(re.sub(r"\s+", " ", node), quote=False)
        if node.name in {"script", "style"}:
            return ""
        if node.name == "img":
            return escape(f"[Picture not included: {node.get('alt') or 'no description'}]", quote=False)
        text = "".join(map(self.inline, node.contents))
        if node.name == "br" or node.name in BLOCK_TAGS:
            return f"\n{text}\n"
        if "\n" in text or not text.strip():
            return text
        if node.name in _EMPHASIS or node.name in {"u", "s", "sub", "sup"}:
            return f"<{_EMPHASIS.get(node.name, node.name)}>{text}</{_EMPHASIS.get(node.name, node.name)}>"
        if node.name == "a" and url_scheme(node.get("href", "")) in SAFE_SCHEMES:
            return f'<a href="{escape(re.sub(r"\s", "", node["href"]))}">{text}</a>'
        return text

    def paragraphs(self):
        run = []
        for node in self.soup(["p", "div", "ul", "ol", *HEADING_TAGS]):
            if node.decomposed or node.name == "div" and "mso-list" not in self.look(node):
                continue
            names, item = node.get("class") or (), None
            entry = next(filter(None, (re.fullmatch(r"MsoTo([cf])(\d?)", name) for name in names)), None)
            if entry is None and node.name == "p" and self.contents_of_libreoffice(node):
                item = ["bullet", "", 0, "contents", node]
            elif entry and node.name == "p":
                self.drop_page_number(node)
                item = ["bullet", "", int(entry[2] or 1) - 1, "contents", node]
            elif node.name in {"ul", "ol"}:
                item = self.google_list(node, names)
            else:
                item = self.word_item(node, names)
                text = " ".join(node.get_text().split())
                if node.name == "p" and item is None and {"MsoTitle", "title"} & set(names) and node.find_parent("table") is None \
                        and 0 < len(text) <= 120 and len(text.split()) <= 12 and not text.endswith((".", ":", ";", ",")):
                    node.name = "h1"
                elif node.name == "p" and {"MsoQuote", "MsoIntenseQuote", "quotations"} & set(names):
                    node.wrap(self.soup.new_tag("blockquote"))
            if run and (item is None or _next(run[-1][-1]) is not node):
                self.write_list(run)
                run = []
            if item is not None and not _blank(node):
                run.append(item)
        if run:
            self.write_list(run)
        for node in self.soup("li"):
            inner = node.find_all("p", recursive=False)
            if len(inner) == 1 and _next(inner[0]) in (None, node.find(["ul", "ol"])):
                inner[0].unwrap()
        for node in self.soup("span"):
            if "mso-tab-count" in self.look(node):
                node.string = "\t"

    def word_item(self, node, names):
        """List place and label of a paragraph; the label is taken out of it."""
        margin = None
        label = next((span for span in node("span") if self.look(span).get("mso-list", "").lower() == "ignore"), None)
        if label is None:  # "Web page, filtered" keeps only the small gap behind the label
            gap = next((span for span in node("span") if self.look(span).get("font", "").startswith("7.0pt") and _blank(span)), None)
            label = gap and next(part for part in [gap, *gap.parents] if part.parent is node)
            if label is None or _next(label) is None and label.next_sibling is None or label.get_text().strip() == "" or \
                    gap.next_sibling is not None and gap.next_sibling.get_text().strip():
                return None
            margin = re.match(r"([\d.]+)(pt|cm|in)?", self.look(node).get("margin-left", "0"))
            margin = float(margin[1]) * {"cm": 28.35, "in": 72}.get(margin[2], 1) if margin else 0.0
        text = " ".join(label.get_text().split())
        bullet = not any(map(str.isalnum, text)) or text == "o"
        place = _LIST.search(self.look(node).get("mso-list", ""))
        if node.name in HEADING_TAGS or node.find_parent("table") is not None:
            label.replace_with("" if bullet else text + " ")
            return None
        label.decompose()
        depth = next(filter(None, (re.fullmatch(r"MsoList(?:Bullet|Number)([2-5])(?:CxSp\w+)?", name) for name in names)), None)
        level = margin if margin is not None else max(0, int(place[1]) - 1) if place else 0
        return ["bullet" if bullet else "ordered", "" if bullet else text,
                int(depth[1]) - 1 if depth and not level else level, place[2] if place else "", node]

    def google_list(self, node, names):
        """Google Docs writes each level of a list as a list of its own; its class ends with the level."""
        place = next(filter(None, (re.fullmatch(r"lst-(kix_\w+)-(\d)", name) for name in names)), None)
        if place is None or node.find_parent(["li", "table"]) is not None:
            return None
        start = str(node.get("start", "1"))
        return [node.name, int(start) if re.fullmatch("[0-9]{1,8}", start) else 1, int(place[2]), place[1], node]

    def drop_page_number(self, node):
        tabs = [span for span in node("span") if "mso-tab-count" in self.look(span)]
        if not tabs:  # "Web page, filtered" writes the dots as text
            dotted = re.search(r"\s*\.{4,}\s*(?:\d+|[ivxlc]+)\s*$", node.get_text()[-400:])
            left = len(node.get_text()) - len(dotted[0]) if dotted else 0
            for text in node.find_all(string=True) if dotted else ():
                text.replace_with(text[:left])
                left = max(0, left - len(text))
            return
        behind, text = [], tabs[-1].next_element
        while text is not None and node in text.parents:
            if text.name is None and tabs[-1] not in text.parents:
                behind.append(text)
            text = text.next_element
        if PAGE_NUMBER_PATTERN.fullmatch("".join(behind).strip()):
            for text in [*behind, tabs[-1]]:
                text.extract()
            self.warnings.append("Page numbers in the table of contents were left out; entries link to their headings.")

    def contents_of_libreoffice(self, node):
        """Whether this is a link to a heading with a page number behind a tab, which is taken out."""
        link = node.find("a", href=True)
        text = link.find_all(string=True)[-1:] if link is not None and link["href"].startswith("#__RefHeading") else ()
        entry, _, page = (text[0] if text else "").rpartition("\t")
        if not entry or not PAGE_NUMBER_PATTERN.fullmatch(page.strip()) or link.get_text().strip() != node.get_text().strip():
            return False
        text[0].replace_with(entry)
        self.warnings.append("Page numbers in the table of contents were left out; entries link to their headings.")
        return True

    def write_list(self, run):
        from .legacy_word import list_to_html
        items, margins = [], sorted({level for _, _, level, *_ in run if isinstance(level, float)})
        for kind, label, level, number, node in run:
            level = min(margins.index(level), 8) if isinstance(level, float) else level
            if node.name == "p" or node.name == "div":
                items.append((kind, label, level, number, node.decode_contents()))
                continue
            for index, item in enumerate(node.find_all("li", recursive=False)):
                items.append(("ordered" if kind == "ol" else "bullet", f"{label + index}." if kind == "ol" else "",
                              level, number, item.decode_contents()))
        first = run[0][-1]
        for node in list(BrowserLikeSoup(list_to_html(items), "html.parser").contents):
            first.insert_before(node.extract())
        _remove([node for *_, node in run])

    # Code and emphasis -----------------------------------------------------------------------------------------------

    def font(self, text, outer):
        for node in text.parents:
            family = self.look(node).get("font-family") or node.get("face")
            if family:
                return family.split(",")[0].strip(" \"'").lower()
            if node is outer:
                return ""
        return ""

    def code(self):
        """Code by its font, under the rules of docx_structure._mark_code."""
        for node in self.soup("pre"):  # Word writes one for each line
            lines = [node]
            while not node.decomposed and (after := _next(lines[-1])) is not None and after.name == "pre" and "class" not in after.attrs:
                lines.append(after)
            for line in lines[1:]:
                node.append("\n")
                node.extend(list(line.contents))
            _remove(lines[1:])
        plain, mono, fonts = 0, {}, {}
        for node in self.soup("p"):
            texts = [text for text in node.find_all(string=True) if text.strip()]
            if not texts:
                continue
            plain += 1
            fonts[id(node)] = found = {self.font(text, node) for text in texts}
            if found <= CODE_FONTS and "MsoPlainText" not in (node.get("class") or ()):
                mono[id(node)] = node
        if not mono and not any(found & CODE_FONTS for found in fonts.values()) or 2 * len(mono) > plain:
            return  # a document typed in Courier is not all code
        for node in self.soup(["span", "font"]):
            outer = node.find_parent("p")
            if outer is None or id(outer) in mono or node.find(["br", "img", "a", "code", *BLOCK_TAGS]) or node.find_parent("code") \
                    or not fonts.get(id(outer), set()) & CODE_FONTS:
                continue
            text = node.get_text()
            if text.strip() and len(text) <= 120 and all(self.font(part, node) in CODE_FONTS for part in node.find_all(string=True)
                                                         if part.strip()):
                node.name, node.string = "code", text
        done = set()
        for node in mono.values():
            if id(node) in done or node.find_parent(["li", "table"]) is not None or node.find("img"):
                continue
            group = [node]
            while (after := _next(group[-1])) is not None and id(after) in mono and not after.find("img"):
                group.append(after)
            done.update(map(id, group))
            for line in (line for part in group for line in part("br")):
                line.replace_with("\0")
            lines = [re.sub(r"[ \t]*[\r\n]+[ \t]*", " ", part.get_text()).replace("\xa0", " ").replace("\0", "\n") for part in group]
            shown = [line for text in lines for line in text.split("\n")]
            if any(fonts[id(part)] & COURIER_FONTS for part in group) and not (
                    max(map(len, shown)) <= 120 and any(map(CODE_LINE_PATTERN.search, shown))):
                for part in group:
                    for text in part.find_all(string=re.compile("\0")):
                        text.replace_with(self.soup.new_tag("br"))
                continue
            node.name, node.string = "pre", "\n".join(lines)
            _remove(group[1:])

    def tabs(self):
        """Lines with the same three or more columns become a table, any other tab a space or a visible gap, as in
        docx_structure._place_tabs."""
        lines, after = [], None
        for paragraph in self.soup(["p", "li", *HEADING_TAGS]):
            tabs = {id(node.contents[0]): node for node in paragraph("span") if "mso-tab-count" in self.look(node) and node.string == "\t"}
            if not tabs:
                continue
            columns = self.columns(paragraph, tabs) if paragraph.name == "p" and paragraph.find_parent(["table", "li"]) is None else None
            if columns:
                shape = len(columns), self.look(paragraph).get("tab-stops")
                if not lines or shape != lines[-1][0] or _next(after) is not paragraph:
                    lines.append((shape, []))
                lines[-1][1].append((paragraph, columns))
                after = paragraph
            before, texts = "", list(paragraph.find_all(string=True))
            for index, text in enumerate(texts):
                if id(text) not in tabs:
                    before = (before + text)[-200:]
                    continue
                behind = next((other.strip() for other in texts[index + 1:index + 50] if other.strip()), "")
                near = paragraph.name in HEADING_TAGS or not before.strip() or behind[:1] in ":;,.)" \
                    or re.search(r"[^\w\s\"'\u201d%]$|^[\d.]+$", before.strip())
                gap = "" if not behind or before[-1:] in {" ", "\u2003"} else " " if near else "\u2003"
                tabs[id(text)].string = gap
                before += gap
        for _, rows in lines:
            if len(rows) < 2:
                continue
            table = self.soup.new_tag("table")
            rows[0][0].insert_before(table)
            for paragraph, columns in rows:
                line = self.soup.new_tag("tr")
                table.append(line)
                for column in columns:
                    cell = self.soup.new_tag("td")
                    cell.extend(column)
                    line.append(cell)
            _remove([paragraph for paragraph, _ in rows])

    def columns(self, paragraph, tabs):
        """The contents of each column of a line, or None when it is not a row."""
        if paragraph.find(["br", "img"]):
            return None
        if all(node.parent is paragraph for node in tabs.values()):
            cells, marks = [[]], {id(node) for node in tabs.values()}
            for node in paragraph.contents:
                if id(node) not in marks:
                    cells[-1].append(node)
                elif any(part.get_text().strip() for part in cells[-1]):  # two tabs in a row are one gap
                    cells.append([])
        elif paragraph.find(["a", "b", "strong", "i", "em", "sup", "sub"]) is None:
            cells = [[part.strip()] for part in paragraph.get_text().split("\t") if part.strip()]
        else:
            return None
        texts = ["".join(part if isinstance(part, str) else part.get_text() for part in cell).strip() for cell in cells]
        if len(cells) < 3 or any(len(text) > 60 or not re.search(r"\w", text) for text in texts) or \
                re.fullmatch(r"\(?[\w.]{1,8}[.)]", texts[0]):  # a typed label: an item, not a row
            return None
        return cells

    def emphasis(self):
        """Bold and italic that only a style names, and one mark for neighbours that share it."""
        for node in self.soup(["span", *_EMPHASIS]):
            look = self.look(node)
            weight, slant = look.get("font-weight", ""), look.get("font-style", "")
            if node.name in _EMPHASIS:
                if re.match(r"normal|[1-5]00", weight) and _EMPHASIS[node.name] == "strong" or slant == "normal" and _EMPHASIS[node.name] == "em":
                    node.name = "span"  # Google Docs puts everything it copies into such a <b>
                else:
                    node.name = _EMPHASIS[node.name]
                continue
            wanted = [tag for tag, on in (
                ("strong", re.match(r"bold|[6-9]00", weight) and node.find_parent(["strong", *HEADING_TAGS]) is None),
                ("em", slant == "italic" and node.find_parent("em") is None),
                ("s", "line-through" in look.get("text-decoration", "") and node.find_parent(["s", "del"]) is None),
                ("sup", look.get("vertical-align") == "super"), ("sub", look.get("vertical-align") == "sub")) if on]
            if not wanted or not node.get_text().strip() or node.find(BLOCK_TAGS) or node.find_parent(["pre", "code"]):
                continue
            node.name = wanted[0]
            for tag in wanted[1:]:
                inner = self.soup.new_tag(tag)
                inner.extend(list(node.contents))
                node.append(inner)
        for node in self.soup(["span", "font"]):
            if len(node.parent.contents) < 2000:  # each takes a search through its neighbours
                node.unwrap()
        for node in self.soup(["strong", "em", "s", "code"]):
            before = node.previous_sibling
            if before is not None and before.name == node.name and node.find_parent("pre") is None:
                before.extend(list(node.contents))
                node.extract()

    def links(self):
        """Keep the places that links of the page point to."""
        wanted = {node["href"].strip()[1:] for node in self.soup("a", href=True) if node["href"].strip().startswith("#")}
        for node in self.soup(["a", *HEADING_TAGS]):
            name = node.get("name") or node.get("id")
            if name and name in wanted and node.find_parent(["pre", "code"]) is None:
                wanted.discard(name)
                place = self.soup.new_tag("a")
                node.insert_before(place) if node.name == "a" else node.insert(0, place)
                replace_with_token(place, f'<a id="{escape(re.sub(r"\s", "", name))}"></a>', self.preserved, inline=True)

    def tables(self):
        """Tables with visible lines are data, and their cells hold no wrappers."""
        data = set()
        for table in self.soup("table"):
            outer = table.find_parent("table")
            if str(table.get("border") or "0") != "0" and len(table(["td", "th"], limit=2)) > 1:
                table["role"] = "table"
            if "role" in table.attrs or id(outer) in data or outer is None and table.find("table") is None:
                data.add(id(table))  # any other one may only place text
            row = table.find("tr")
            if id(table) in data and row is not None and table.find("table") is None and table.find("th") is None \
                    and not any(map(cell_spans, table("td"))):
                for cell in row("td"):
                    cell.name = "th"
        for node in self.soup(["table", "thead", "tbody", "tfoot", "tr", "td", "th"]):
            if node.name == "thead":
                for cell in node("td"):
                    cell.name = "th"
            for child in [child for child in node.contents if child.name is None and not child.strip()]:
                if node.name not in {"td", "th"} or {getattr(child.previous_sibling, "name", None),
                                                     getattr(child.next_sibling, "name", None)} <= {None, "p", "table"}:
                    child.extract()
            if node.name in {"td", "th"} and node.find("table", recursive=False) and node.contents[-1].name == "p" \
                    and _blank(node.contents[-1]):
                node.contents[-1].extract()  # Word needs a paragraph behind an inner table
            if node.name in {"td", "th"} and len(node.contents) == 1 and node.contents[0].name == "p" \
                    and id(node.find_parent("table")) in data:
                node.contents[0].unwrap()


def tidy_office_page(soup, preserved, options):
    """Returns warnings."""
    return _OfficePage(soup, preserved, options).tidy()
