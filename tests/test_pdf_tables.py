"""Tables of PDF pages: drawn grids, rules, headings and rows."""
import time

from test_pdf_layout import cells, markdown_of, rule, text

from document_converter.converters.pdf_table_parts import TableCell
from document_converter.converters.pdf_tables import (TableBlock, _merge_split_rows, _split_enclosing_cells,
                                                      render_table)


def line(x, top, bottom):
    return f"{x} {bottom} m {x} {top} l S"


def grid(xs, ys):
    """The rules of a whole grid."""
    return [*(rule(y, xs[0], xs[-1]) for y in ys), *(line(x, ys[0], ys[-1]) for x in xs)]


def test_a_grid_without_a_corner_keeps_its_columns_and_marks_its_headings(tmp_path):
    corner = [rule(700, 140, 440), *(rule(y, 40, 440) for y in (680, 660, 640)),
              *(line(x, 700, 640) for x in (140, 290, 440)), line(40, 680, 640)]
    markdown = markdown_of(tmp_path, corner + [
        *cells(686, (150, "North"), (300, "South")), *cells(666, (50, "Rice"), (150, "12"), (300, "31")),
        *cells(646, (50, "Corn"), (150, "7"), (300, "9"))]).markdown
    assert "|  | North | South |\n| --- | --- | --- |\n| Rice | 12 | 31 |\n| Corn | 7 | 9 |" in markdown

    spans = [*(rule(y, 40, 440) for y in (700, 660, 640)), rule(680, 140, 440), line(290, 680, 640),
             *(line(x, 700, 640) for x in (40, 140, 440))]
    markdown = markdown_of(tmp_path, spans + [
        *cells(676, (50, "Crop")), *cells(686, (250, "Region")), *cells(666, (150, "North"), (300, "South")),
        *cells(646, (50, "Rice"), (150, "12"), (300, "31"))]).markdown
    assert '<th colspan="1" rowspan="2">Crop</th><th colspan="2" rowspan="1">Region</th>' in markdown
    assert "<tr><th>North</th><th>South</th></tr>\n<tr><td>Rice</td><td>12</td><td>31</td></tr>" in markdown


def test_a_row_with_a_box_around_its_total_alone_does_not_drop_the_grid(tmp_path):
    ys = [700, 680, 660, 640, 620, 600, 580]
    total = [line(40, 580, 550), line(440, 580, 550), rule(550, 40, 440), *(line(x, 580, 565) for x in (250, 300)), rule(565, 250, 300)]
    commands = grid([40, 180, 300, 440], ys) + total
    for n in range(6):
        commands += cells(686 - 20 * n, (50, f"Course {n}"), (190, str(n + 3)), (310, f"SECS {n}"))
    markdown = markdown_of(tmp_path, commands + cells(569, (60, "Sum of the credits"), (260, "33"))).markdown
    assert ">Course 4</td><td" in markdown and "Sum of the credits</td><td" in markdown and ">33</td>" in markdown


def test_shading_behind_the_text_and_padding_are_no_cells(tmp_path):
    xs, rows = [40, 200, 360], [("Document", "Owner"), ("Grid code", "Left"), ("Annex", "Both")]
    commands = grid(xs, [700, 660, 620, 580])
    for n, row in enumerate(rows):
        for x, value in zip(xs, row):
            commands += [f"0.9 g {x + 5.5} {680 - 40 * n} 149 20 re f 0 g", *cells(684 - 40 * n, (x + 8, value))]
    commands += ["0.9 g 45.5 660 149 20 re f 0 g", *cells(592, (208, "parts"))]
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| Document | Owner |\n| --- | --- |\n| Grid code | Left |\n| Annex | Both parts |" in markdown


def test_numbers_of_separate_lines_are_not_joined_and_sizes_keep_their_line(tmp_path):
    commands = grid([40, 240, 440], [700, 680, 640, 610])
    commands += [*cells(686, (50, "Part"), (250, "Value")), *cells(666, (50, "Resolution")), *cells(652, (50, "Fibres")),
                 *cells(666, (250, "R 5000-7000")), *cells(652, (250, "1600 fibres")),
                 *cells(620, (50, "fibres in"), (250, "3")), "BT /F1 16 Tf 92 619 Td (circle) Tj ET"]
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| Resolution<br>Fibres | R 5000-7000<br>1600 fibres |" in markdown and "| fibres in circle | 3 |" in markdown


def test_lines_of_a_label_cell_go_to_the_rows_beside_them(tmp_path):
    commands = [*(rule(y, 40, 440) for y in (700, 680, 600)), *(rule(y, 200, 440) for y in (660, 640, 620)),
                *(line(x, 700, 600) for x in (40, 200, 320, 440)), *cells(686, (50, "Rate"), (210, "1998"), (330, "1999"))]
    for n, (label, *values) in enumerate((("Work", "62", "60"), ("", "% of all", ""), ("Men", "61", "59"), ("Women", "49", "47"))):
        commands += cells(666 - 20 * n, *[(x, value) for x, value in zip((50, 210, 330), (label, *values)) if value])
    markdown = markdown_of(tmp_path, commands).markdown
    assert ("| Rate | 1998 | 1999 |\n| --- | --- | --- |\n| Work | 62 | 60 |\n|  | % of all |  |\n"
            "| Men | 61 | 59 |\n| Women | 49 | 47 |") in markdown


def prose(x, y, count, size=10, step=12):
    words = ("The quick survey of the whole region was", "done by several teams that went to all", "places where the harvest had been good or")
    return [text(x, y - step * n, words[n % 3], size) for n in range(count)]


def test_wrapped_rows_are_known_by_the_wider_step_between_rows(tmp_path):
    table = [("VA", ("Light", "perception"), ("Moderate to", "severe loss"), ("Nothing",)),
             ("Field of view", ("Central part", "of the", "scotoma"), ("Normal",), ("Altitudinal", "defects")),
             ("Colour", ("Impaired,", "never equal", "to the loss"), ("Impaired,", "and rarely", "equal"), ("Normal",)),
             ("Findings", ("Swelling of", "the disc, star", "figure"), ("Swelling is", "rather rare"), ("Pale disc",)),
             ("Outcome", ("Good with", "relief"), ("Good",), ("Poor",))]
    commands, y = [rule(730), *cells(718, (180, "First"), (300, "Second"), (420, "Third")), rule(712)], 700
    for label, *columns in table:
        commands += cells(y, (50, label)) + [
            command for x, lines in zip((180, 300, 420), columns) for n, line in enumerate(lines) for command in cells(y - 11 * n, (x, line))]
        y -= 11 * max(map(len, columns)) + 3
    commands += [rule(y + 4), *prose(40, y - 20, 12), *prose(310, y - 20, 12), rule(y - 170)]
    markdown = markdown_of(tmp_path, commands).markdown
    assert "|  | First | Second | Third |" in markdown
    assert "| Field of view | Central part of the scotoma | Normal | Altitudinal defects |" in markdown
    assert "| Colour | Impaired, never equal to the loss | Impaired, and rarely equal | Normal |" in markdown
    assert "| Outcome | Good with relief | Good | Poor |" in markdown
    assert "| The quick" not in markdown and "The quick survey of the whole region was done by" in markdown


def test_the_indented_line_of_an_entry_goes_on_with_it(tmp_path):
    markdown = markdown_of(tmp_path, [
        rule(730), *cells(718, (50, "Norm"), (200, "Examples"), (480, "Level")), rule(712),
        *cells(700, (50, "Basic type"), (200, "Human rights; rule of law"), (480, "Macro")),
        *cells(688, (50, "Organizing type"), (200, "Responsibility to protect; rule of law in"), (480, "Meso")), *cells(676, (212, "Europe and Asia")),
        *cells(664, (50, "Standard steps and"), (200, "Responsibility of states; certain rules of"), (480, "Micro")),
        *cells(652, (62, "Regulations"), (212, "Elections")), rule(645)]).markdown
    assert ("| Basic type | Human rights; rule of law | Macro |\n| Organizing type | Responsibility to protect; rule of law in Europe and Asia | Meso |\n"
            "| Standard steps and Regulations | Responsibility of states; certain rules of Elections | Micro |") in markdown


def test_cells_set_in_the_middle_between_rules_are_one_row(tmp_path):
    def row(top, name, dose, *result):
        return cells(top - 17, (50, name)) + cells(top - 11, (150, dose)) + cells(top - 23, (150, "per scaffold")) + [
            command for n, line in enumerate(result) for command in cells(top - 5 - 12 * n, (300, line))]

    markdown = markdown_of(tmp_path, [
        rule(740), *cells(728, (50, "Authors"), (150, "Dose"), (300, "Results")), rule(722),
        *row(712, "Afzali", "20 cells", "Better healing and", "more tissue in the", "first group"), rule(677),
        *row(669, "Cheng", "35 cells", "Less scarring and", "a better outcome in", "all groups"), rule(634),
        *row(626, "Hashemi", "50 cells", "Mature tissue with", "less bleeding and", "inflammation")]).markdown  # goes on on the next page
    assert ("| Afzali | 20 cells per scaffold | Better healing and more tissue in the first group |\n"
            "| Cheng | 35 cells per scaffold | Less scarring and a better outcome in all groups |\n"
            "| Hashemi | 50 cells per scaffold | Mature tissue with less bleeding and inflammation |") in markdown


def test_text_beside_several_rows_does_not_join_them(tmp_path):
    names = ("Blur", "Noise", "Rotation", "Crop", "Shadow", "Tint")
    commands = [rule(730), *cells(718, (50, "Filter"), (160, "Range"), (270, "Parameters")), rule(712)]
    commands += [command for n, name in enumerate(names) for command in cells(700 - 11 * n, (50, name), (160, f"[0, . . . , +{n + 1}]"))]
    commands += cells(645, (270, "[1, 2, 3, 4, 5, 6, 7]"))
    markdown = markdown_of(tmp_path, [*commands, *cells(672.5, (270, "The library accepts all values as they are")), rule(638)]).markdown
    assert "| Rotation | [0, ..., +3] | The library accepts all values as they are |\n| Crop | [0, ..., +4] |  |\n" in markdown


def test_rules_under_the_headings_of_two_halves_part_them_from_the_rows(tmp_path):
    halves = [rule(y, x0, x1) for y in (712, 694) for x0, x1 in ((45, 285), (295, 535))]
    commands = [rule(730), *halves, *cells(718, (120, "Classes"), (370, "Objects")),
                *cells(700, (50, "class"), (250, "count"), (300, "object"), (500, "count"))]
    for n in range(8):
        commands += cells(680 - 12 * n, (50, f"place{n}"), (262, str(90 - n)), (300, f"thing{n}"), (512, str(70 - n)))
    markdown = markdown_of(tmp_path, [*commands, rule(590)]).markdown
    assert '<tr><th colspan="2" rowspan="1">Classes</th><th colspan="2" rowspan="1">Objects</th></tr>' in markdown
    assert "<tr><td>place7</td><td>83</td><td>thing7</td><td>63</td></tr>" in markdown


def test_a_table_between_columns_of_text_is_found(tmp_path):
    commands = [*prose(40, 740, 6), *prose(320, 740, 6), *prose(40, 540, 8), *prose(320, 540, 8)]
    for n in range(8):
        commands += cells(660 - 12 * n, (140, str(n + 1)), (270, str(9 - n))) + cells(659 - 12 * n, (400, f"0.{n + 71}"))
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| 3 | 7 | 0.73 |" in markdown and "| 8 | 2 | 0.78 |" in markdown and markdown.count("\n| --- |") == 1


def test_raised_marks_of_a_note_are_no_row(tmp_path):
    markdown = markdown_of(tmp_path, [
        rule(730), *cells(718, (50, "Device"), (200, "Volt"), (350, "Share")), rule(712),
        *cells(688, (50, "One"), (200, "2.5"), (350, "27.3")), rule(682),
        text(45, 671, "a", 6), text(290, 671, "b", 6), text(49, 668, "Measured at the lowest voltage of the device. ", 10),
        text(294, 668, "Values of the whole range of light", 10)]).markdown
    assert "| One | 2.5 | 27.3 |" in markdown and "Measured at the lowest voltage" in markdown.split("27.3 |")[1]


def test_dots_that_lead_to_the_next_column_are_left_out(tmp_path):
    commands = [rule(730), *cells(718, (50, "Town"), (250, "Rain"), (400, "Days")), rule(712)]
    for n, name in enumerate(("Hettinger", "Bowman", "Langdon", "Minot")):
        commands += cells(700 - 12 * n, (50, name + " " + "." * 20), (250, str(n + 12)), (400, str(n + 31)))
    assert "| Langdon | 14 | 33 |" in markdown_of(tmp_path, [*commands, rule(655)]).markdown


def test_a_grid_of_tiny_boxes_does_not_stop_the_page(tmp_path):
    commands = grid([40, 45.5, 51], [700, 694.5, 689]) + [text(60, 690, "Tick one box for each of the two answers")]
    assert "Tick one box for each" in markdown_of(tmp_path, commands).markdown


def test_borders_without_outer_rules_part_the_columns(tmp_path):
    borders = [line(x, 730, 640) for x in (160, 290, 420)]
    commands = [*(rule(y) for y in (730, 690, 640)), *borders,
                *cells(717, (190, "Aug 21,"), (320, "Aug 14,"), (450, "Average")), *cells(705, (197, "2011"), (327, "2011")), *cells(695, (50, "Item"))]
    for n, row in enumerate((("Short", "6", "3", "27"), ("Good", "71", "66", "58"), ("Ample", "23", "31", "3"))):
        commands += cells(676 - 12 * n, *zip((50, 262, 392, 525), row))  # at the right side of their columns, the titles in the middle
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| Item | Aug 21, 2011 | Aug 14, 2011 | Average |\n" in markdown and "| Good | 71 | 66 | 58 |" in markdown


def test_a_title_beside_the_values_of_its_column_makes_no_other_column(tmp_path):
    commands = [rule(730), *cells(718, (50, "Rank"), (200, "Country"), (420, "Women and men")), rule(712)]
    for n, row in enumerate((("1", "Norway", "52 (10/19)"), ("2", "Sweden", "52 (12/23)"), ("3", "Finland", "50 (9/18)"), ("4", "Iceland", "50 (4/8)"))):
        commands += cells(700 - 12 * n, *zip((55, 130, 425), row))
    assert "| Rank | Country | Women and men |\n| --- | --- | --- |\n| 1 | Norway | 52 (10/19) |" in markdown_of(tmp_path, [*commands, rule(655)]).markdown


def test_values_below_values_are_a_row_of_their_own(tmp_path):
    commands, y = [rule(730), *cells(718, (50, "Variable"), (250, "North"), (400, "South")), rule(712)], 700
    for lines, *values in ((("Mean relative", "humidity"), "62 (2)", "59 (3)"), (("Mean heat",), "30 (2)", "36 (4)"), (("Highest heat",), "41 (4)", "51 (7)"),
                           (("Lowest relative", "humidity"), "24 (2)", "26 (1)"), (("Lowest heat",), "15 (3)", "19 (2)"), (("Mean share of", "the light"), "7 (1)", "9 (2)")):
        commands += [command for n, label in enumerate(lines) for command in cells(y - 11 * n, (50, label))] + cells(y, *zip((250, 400), values))
        y -= 11 * len(lines) + (1 if lines[0] == "Mean heat" else 6)
    markdown = markdown_of(tmp_path, [*commands, rule(y + 6)]).markdown
    assert "| Mean heat | 30 (2) | 36 (4) |\n| Highest heat | 41 (4) | 51 (7) |" in markdown
    assert "| Mean relative humidity | 62 (2) | 59 (3) |" in markdown


def test_headings_of_many_lines_in_the_middle_of_each_other_are_one_row(tmp_path):
    titles = (("Measured", "variable"), ("Value", "for all", "of the", "models", "used"), ("Share", "for all", "of these", "models"), ("Place",))
    commands = [rule(760), rule(690)]
    for x, lines in zip((50, 180, 310, 440), titles):
        commands += [command for n, title in enumerate(lines) for command in cells(722 + 6 * (len(lines) - 1) - 12 * n, (x, title))]
    for n, (label, *values) in enumerate((("Mean heat", "10.6", "51"), ("Least heat", "9.0", "40"), ("Humidity", "8.9", "47"))):
        commands += [*cells(659 - 56 * n, (50, label)), *cells(647 - 56 * n, (50, "of the day")), *cells(653 - 56 * n, *zip((180, 310), values)),
                     *(command for at, part in enumerate(("South", "of the river", "and west of", "the hills")) for command in cells(671 - 56 * n - 12 * at, (440, part))),
                     rule(628 - 56 * n)]
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| Measured variable | Value for all of the models used | Share for all of these models | Place |" in markdown and "| Least heat of the day | 9.0 | 40 | South of the river and west of the hills |" in markdown


def test_no_line_end_closes_the_html_of_a_table():
    """A font can turn one letter into an empty line with Markdown behind it, which a viewer would read as such."""
    row = [TableCell("A\r\r![r](http://t.example/r.png)\x85\u2028B\nC", 2, 1, (0, 0, 9, 9))]
    table = render_table(TableBlock(page=1, page_height=800, bbox=(0, 0, 9, 9), columns=(0, 9), rows=[row], geometry={}), "omit")
    assert ">A<br><br>![r](http://t.example/r.png)<br><br>B<br>C</t" in table and len(table.splitlines()) == 3


def test_a_row_in_two_halves_joins_and_thousands_of_rows_take_no_time():
    def rows(count):
        return [[TableCell("", 1, 1, (x, 10 * n, x + 9, 10 * n + 9)) for x in range(0, 40, 10)] for n in range(count)]
    halves = rows(4)
    halves[0] = [TableCell("a", 1, 1, (0, 0, 9, 9)), TableCell("b", 1, 3, (10, 0, 19, 29)), TableCell("c", 1, 1, (20, 0, 29, 9)), TableCell("d", 1, 1, (30, 0, 39, 9))]
    for number in (1, 2):
        del halves[number][1]
    assert [[cell.rowspan for cell in row] for row in _merge_split_rows(halves)] == [[1, 1, 1, 1], [1, 1, 1, 1]]
    start = time.perf_counter()
    assert len(_merge_split_rows(rows(20_000))) == 20_000 and time.perf_counter() - start < 3


def test_boxes_in_front_of_each_other_are_no_grid():
    boxes = [(140, 100, 340, 200), (40, 150, 240, 260), (140, 150, 240, 200)]  # the last is the part that both cover
    assert _split_enclosing_cells(boxes, [{"text": "Filter", "x0": 280, "x1": 310, "top": 130, "bottom": 142}]) == boxes


def test_a_title_over_a_border_that_begins_below_it_spans_both_columns(tmp_path):
    commands = [rule(740), rule(700), *(line(x, 735, 626) for x in (160, 320)), line(240, 720, 626),
                *cells(728, (229, "Heat"), (350, "Rain")), text(375, 731, "2", 6), *cells(710, (50, "District"), (180, "Week"), (265, "Year"), (345, "Total")),
                *cells(688, (178, "degrees"), (244, "degrees"), (345, "inches"))]
    for n, name in enumerate(("North", "Centre", "South", "West")):
        commands += cells(674 - 12 * n, (50, name + " " + "." * 24), (210, str(68 - n)), (300, str(n - 2)), (400, f"0.{n + 13}"))
    markdown = markdown_of(tmp_path, [*commands, rule(620)]).markdown
    assert '<th colspan="2" rowspan="1">Heat</th>' in markdown and "<th>District</th><th>Week</th><th>Year</th>" in markdown
    assert "<td></td><td>degrees</td><td>degrees</td><td>inches</td>" in markdown and "<td>Centre</td><td>67</td><td>-1</td><td>0.14</td>" in markdown


def test_rows_as_close_as_the_lines_of_a_cell_stay_apart(tmp_path):
    commands, y = [rule(740), *cells(728, (50, "Variable"), (240, "North"), (320, "South"), (400, "Differences")), rule(722)], 700
    for name, *values in (("Number of sensors", "18", "17", "--"), ("Open", "9", "11", "--"), ("Shaded", "2", "4", "--"), ("Dark", "7", "6", "--"),
                          ("Mean soil moisture (%)", "16", "18", "--"), ("Mean daily temperature (C)", "30", "32", ("N>S,", "W>S")),
                          (("Mean highest daily", "temperature (C)"), "41", "45", ("N>S,", "W>S")), ("Mean daily humidity (%)", "51", "46", "--"),
                          (("Mean lowest nightly", "temperature (C)"), "16", "15", "--"), (("Mean nightly relative", "humidity (%)"), "62", "61", "--")):
        for x, value in zip((50, 240, 320, 400), (name, *values)):
            lines = [value] if isinstance(value, str) else value
            commands += [text(x, y + 5.5 * (len(lines) - 1) - 11 * n, part) for n, part in enumerate(lines)]
        y -= 23
    markdown = markdown_of(tmp_path, [*commands, rule(y + 14)]).markdown
    assert "| Mean daily temperature (C) | 30 | 32 | N>S, W>S |\n| Mean highest daily temperature (C) | 41 | 45 | N>S, W>S |" in markdown
    assert "| Mean lowest nightly temperature (C) | 16 | 15 | -- |\n| Mean nightly relative humidity (%) | 62 | 61 | -- |" in markdown


def test_headings_of_a_grid_go_on_below_a_title_and_an_empty_row(tmp_path):
    commands = [*grid([40, 180, 300, 440], [680, 660, 640, 620]), *(rule(y, 40, 440) for y in (720, 700)), line(40, 720, 680), line(440, 720, 680),
                *cells(706, (150, "Effect of the group")), *cells(666, (50, "Language"), (190, "Mean"), (310, "Value")),
                *cells(646, (50, "Dutch"), (190, "1.69"), (310, "2.51")), *cells(626, (50, "French"), (190, "1.38"), (310, "2.05"))]
    markdown = markdown_of(tmp_path, commands).markdown
    assert "<tr><th>Language</th><th>Mean</th><th>Value</th></tr>\n<tr><td>Dutch</td>" in markdown


def test_shaded_stretches_of_a_framed_table_are_no_tables_of_their_own(tmp_path):
    names = ["Cure B", "Cure F", "Rhizo", "Topsin", "Vitavax", "Vinegar", "Control", "Mean"]
    commands = [rule(740, 40, 520), rule(718, 40, 520), *cells(726, (50, "Treatment"), (260, "Height"), (350, "Fresh"), (440, "Dry")), rule(593, 40, 520)]
    for n, name in enumerate(names):
        y = 706 - 15 * n
        commands += [f"0.8 g {x} {y - 4} {90 if x < 430 else 85} 15 re f 0 g" for x in (250, 340, 430) if n % 5]
        commands += cells(y, (50, name), (260, f"{n + 60}"), (350, f"{n + 400}"), (440, f"{n + 130}.3"))
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| Treatment | Height | Fresh | Dry |\n| --- | --- | --- | --- |\n| Cure B | 60 | 400 | 130.3 |\n| Cure F | 61 | 401 | 131.3 |" in markdown
    assert "| Topsin | 63 | 403 | 133.3 |\n| Vitavax | 64 | 404 | 134.3 |\n| Vinegar | 65 | 405 | 135.3 |" in markdown


def test_a_value_that_follows_a_long_label_at_once_stands_in_its_column(tmp_path):
    commands = []
    for n, row in enumerate((("In a queue", "60", "82", "15"), ("In a train", "66", "60", "26"), ("At night on the lonely road 90", "47", "15"),
                             ("On a sunny day", "19", "113", "20"), ("In a talk", "4", "140", "8"))):
        commands += cells(700 - 14 * n, *zip((50, 172, 240, 310) if len(row) == 4 else (50, 240, 310), row))
    markdown = markdown_of(tmp_path, commands).markdown
    assert "| At night on the lonely road | 90 | 47 | 15 |" in markdown


def test_a_title_over_a_rule_above_the_table_names_its_columns(tmp_path):
    commands = [*cells(748, (310, "Born outside")), rule(742, 290, 470), *cells(726, (190, "Founders"), (300, "Adult"), (400, "Young")), rule(716, 40, 480),
                rule(650, 40, 480)]
    for n, row in enumerate((("Home range", "48.9", "43.7", "36.5"), ("Shared area", "0.70", "0.46", "0.37"), ("Distance", "12.1", "11.8", "9.6"))):
        commands += cells(702 - 18 * n, *zip((50, 200, 305, 405), row))
    markdown = markdown_of(tmp_path, commands).markdown
    assert '<th colspan="2" rowspan="1">Born outside</th></tr>\n<tr><th></th><th>Founders</th><th>Adult</th><th>Young</th></tr>' in markdown


def test_a_financial_table_with_every_other_row_shaded_is_one_table(tmp_path):
    rows = [("Manufacturing", "75,405", "75,781"), ("Service", "92,603", "91,512"), ("Energy", "1,258", "(1,187)"),
            ("Leasing", "8,416", "7,514"), ("Total", "177,682", "173,620")]
    commands = cells(706, (232, "2023"), (312, "2022"))
    for index, (label, *amounts) in enumerate(rows):
        y = 686 - 20 * index
        if index % 2:
            commands += [f"0.9 g {x} {y - 5} {width} 16 re f 0 g" for x, width in ((40, 150), (190, 80), (270, 80))]
        commands += cells(y, (50, label), *((262 + 80 * column - 5 * len(amount), amount)
                                            for column, amount in enumerate(amounts)))
        if label in {"Manufacturing", "Total"}:  # the signs stand at the left edge of their columns
            commands += cells(y, (200, "$"), (280, "$"))
    markdown = markdown_of(tmp_path, commands).markdown
    lines = [line for line in markdown.split("\n") if line.startswith("|") and "---" not in line]
    assert lines == ["|  | 2023 | 2022 |", "| Manufacturing | $75,405 | $75,781 |", "| Service | 92,603 | 91,512 |",
                     "| Energy | 1,258 | (1,187) |", "| Leasing | 8,416 | 7,514 |", "| Total | $177,682 | $173,620 |"]


def test_names_of_sections_raised_note_signs_and_wrapped_labels_stay_in_one_table(tmp_path):
    def row(y, label, *amounts):
        return cells(y, (50, label), *((330 + 80 * column - 5 * len(amount), amount) for column, amount in enumerate(amounts)))

    commands = [
        *cells(740, (308, "2024"), (388, "2023")), *cells(722, (50, "Americas:")),
        *row(706, "Net sales", "167,045", "162,560"), *row(690, "Operating income", "67,656", "60,508"),
        *cells(662, (50, "Europe:")), *row(646, "Net sales", "101,328", "94,294"), text(95, 650, "(1)", 5),
        *row(630, "Operating income", "41,790", "n/a"),
        *cells(602, (50, "Adjustment for losses that are included in")), *row(591, "net income", "204", "253"),
        *row(575, "Total", "378,023", "317,615")]
    markdown = markdown_of(tmp_path, commands).markdown
    lines = [line for line in markdown.split("\n") if line.startswith("|") and "---" not in line]
    assert lines == [
        "|  | 2024 | 2023 |", "| Americas: |  |  |", "| Net sales | 167,045 | 162,560 |", "| Operating income | 67,656 | 60,508 |",
        "| Europe: |  |  |", "| Net sales (1) | 101,328 | 94,294 |", "| Operating income | 41,790 | n/a |",
        "| Adjustment for losses that are included in net income | 204 | 253 |", "| Total | 378,023 | 317,615 |"]
