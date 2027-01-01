"""In-memory owner exports for the developer workflow survey."""

from collections import Counter
from io import BytesIO
import re
from textwrap import wrap

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.utils import simpleSplit
from reportlab.pdfgen.canvas import Canvas


GROUPS = {"junior": "Junior", "senior": "Senior", "lead": "Team lead", "unknown": "Experience missing"}
CONFIDENTIAL = "Confidential - survey owner use only"
NAVY = "233B50"
BLUE = "336B87"
TEAL = "237A73"
PURPLE = "6555A5"
MUTED = "516475"
LINE = "DAE4EC"
PALE = "F2F6F9"
WHITE = "FFFFFF"
INVALID_XML = re.compile(r"[\x00-\x08\x0b-\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


def _literal_cell(sheet, row, column, value):
    cell = sheet.cell(row, column)
    if isinstance(value, str):
        cell.value = INVALID_XML.sub("\ufffd", value)
        # Keep user text verbatim in Excel without enabling formula evaluation.
        cell.data_type = "s"
    else:
        cell.value = value
    return cell


def build_xlsx(data):
    """Return the workbook containing named responses only."""
    book = Workbook()
    book.properties.title = "Developer workflow survey - named responses"
    book.properties.description = CONFIDENTIAL
    sheet = book.active
    sheet.title = "Named responses"
    sheet.sheet_view.showGridLines = False
    sheet.column_dimensions["A"].width = 2

    questions = []
    headers = ["Employee", "Role group", "Years of experience", "Team lead", "Response ID"]
    widths = [30, 22, 15, 12, 30]
    for index, question in enumerate(data["questions"], 1):
        has_other = any(option["label"] == "Other" for option in question["options"])
        questions.append((question["id"], has_other))
        headers.append(f"Q{index:02d}  {question['question']}")
        widths.append(42)
        if has_other:
            headers.append(f"Q{index:02d}  Other text")
            widths.append(33)

    named = len(data["responses"])
    senior_years = data["senior_years"]
    sheet["B2"] = "Developer workflow survey"
    sheet["B2"].font = Font(name="Helvetica Neue", size=14, bold=True, color=NAVY)
    sheet.row_dimensions[2].height = 22
    for column in range(2, len(headers) + 2):
        sheet.cell(2, column).border = Border(bottom=Side(style="thin", color=LINE))
    for row, label in (
        (3, sheet.title),
        (5, CONFIDENTIAL),
        (6, f"{data['response_count']:,} total responses include {named:,} named and "
            f"{data['private_count']:,} earlier unnamed. "
            "Earlier unnamed responses appear here after employees confirm their saved answers."),
        (7, f"Junior is under {senior_years} years of experience. Senior is {senior_years} years or more. "
            "Team lead takes precedence."),
    ):
        sheet.cell(row, 2, label).font = Font(name="Helvetica Neue", size=10, color=MUTED)

    header_row = 8
    header_font = Font(name="Helvetica Neue", size=10, bold=True, color=WHITE)
    sheet.row_dimensions[header_row].height = 48
    for column, (label, width) in enumerate(zip(headers, widths), 2):
        cell = sheet.cell(header_row, column, label)
        cell.font = header_font
        cell.fill = PatternFill("solid", fgColor=NAVY if column <= 6 else BLUE)
        cell.border = Border(right=Side(style="thin", color=WHITE))
        cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
        sheet.column_dimensions[cell.column_letter].width = width

    body_font = Font(name="Helvetica Neue", size=10, color=NAVY)
    stripe = PatternFill("solid", fgColor=PALE)
    for row, response in enumerate(data["responses"], header_row + 1):
        values = [
            response["name"],
            GROUPS[response["group"]],
            response["years"],
            "Yes" if response["lead"] else "No",
            response["id"],
        ]
        answers = {answer["id"]: answer for answer in response["answers"]}
        for question_id, has_other in questions:
            answer = answers[question_id]
            values.append("\n".join(answer["options"]))
            if has_other:
                values.append(answer["other"] or None)

        lines = 1
        for column, (value, width) in enumerate(zip(values, widths), 2):
            cell = _literal_cell(sheet, row, column, value)
            cell.font = body_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if row % 2 == 0:
                cell.fill = stripe
            if isinstance(value, str):
                lines = max(lines, sum(max(1, len(wrap(line, int(width * .9))))
                                       for line in value.split("\n")))
        sheet.row_dimensions[row].height = min(409, lines * 14 + 4)

    sheet.freeze_panes = "D9"
    sheet.auto_filter.ref = f"B{header_row}:{get_column_letter(len(headers) + 1)}{header_row + named}"
    output = BytesIO()
    book.save(output)
    return output.getvalue()


def _text(pdf, x, y, text, size=10, color=NAVY, bold=False):
    pdf.setFont("Helvetica-Bold" if bold else "Helvetica", size)
    pdf.setFillColor(HexColor("#" + color))
    pdf.drawString(x, y, text)


def _fill(pdf, x, y, width, height, color, radius=0):
    pdf.setFillColor(HexColor("#" + color))
    if radius:
        pdf.roundRect(x, y, width, height, radius, fill=1, stroke=0)
    else:
        pdf.rect(x, y, width, height, fill=1, stroke=0)


def _line(pdf, x, y, width):
    pdf.setStrokeColor(HexColor("#" + LINE))
    pdf.setLineWidth(.55)
    pdf.line(x, y, x + width, y)


def _page_header(pdf, width, height, sizes):
    _fill(pdf, 0, height - 78, width, 78, NAVY)
    _text(pdf, 32, height - 37, "Developer workflow survey", 24, WHITE, bold=True)
    _text(pdf, 32, height - 58, "Response distributions by experience and team leadership", 11, "DAE4EC")
    _text(pdf, width - 225, height - 35, CONFIDENTIAL, 9, WHITE)

    card_width = (width - 64 - 8 * (len(sizes) - 1)) / len(sizes)
    for index, (label, count) in enumerate(sizes):
        x = 32 + index * (card_width + 8)
        _fill(pdf, x, height - 132, card_width, 42, PALE, 4)
        _text(pdf, x + 10, height - 108, f"{count:,}", 15, NAVY, bold=True)
        _text(pdf, x + 10, height - 122, label, 8.5, MUTED)


def _question_chart(pdf, number, question, top, width, series, counts):
    x = 32
    _fill(pdf, x, top - 26, width, 26, PALE, 4)
    _text(pdf, x + 10, top - 17, f"Q{number:02d}", 9, BLUE, bold=True)
    _text(pdf, x + 39, top - 17, question["question"], 11, NAVY, bold=True)
    _text(pdf, x + width - 108, top - 17, "Select all that apply" if question["multi"] else "Select one", 8, MUTED)

    label_width = 275
    series_width = (width - label_width - 10) / len(series)
    first_series_x = x + label_width
    y = top - 42
    _text(pdf, x + 10, y, "Answer option", 8.5, MUTED, bold=True)
    for index, (_, label, denominator, color) in enumerate(series):
        _text(pdf, first_series_x + index * series_width, y, f"{label} (n={denominator:,})", 8.5, color, bold=True)
    y -= 5
    _line(pdf, x + 10, y, width - 20)

    for option in question["options"]:
        label = option["label"]
        y -= 11
        label_lines = simpleSplit(label, "Helvetica", 8.6, label_width - 24)
        for line_index, line in enumerate(label_lines):
            _text(pdf, x + 10, y - 9 * line_index, line, 8.6)
        for index, (key, _, denominator, color) in enumerate(series):
            column = first_series_x + index * series_width
            count = option["count"] if key == "overall" else counts[key][question["id"], label]
            if denominator:
                ratio = count / denominator
                percentage = f"{ratio * 100:.1f}".removesuffix(".0")
                _text(pdf, column, y, f"{count:,}  ({percentage}%)", 8.4)
                bar_width = series_width - 20
                _fill(pdf, column, y - 6, bar_width, 2.5, LINE)
                if count:
                    _fill(pdf, column, y - 6, bar_width * ratio, 2.5, color)
            else:
                _text(pdf, column, y, "n/a", 8.4, MUTED)
        y -= max(9, 9 * (len(label_lines) - 1) + 3)
        _line(pdf, x + 10, y, width - 20)


def _method_panel(pdf, top, width, senior_years):
    _fill(pdf, 32, top - 125, width, 125, PALE, 4)
    _text(pdf, 44, top - 21, "How to read the results", 12, NAVY, bold=True)
    notes = (
        "Overall includes every submission. The role columns compare named responses with experience or a team lead designation.",
        f"Junior is under {senior_years} years of experience. Senior is {senior_years} years or more. Team lead takes precedence.",
        "Experience missing counts named responses without years of experience or a team lead designation.",
        "Earlier unnamed responses count only in Overall until employees confirm their saved answers.",
        "Each percentage uses the column sample size. Multi-select percentages can add up to more than 100%.",
        "A single response can shift percentages in a small sample. Empty groups are shown as n/a.",
    )
    for index, note in enumerate(notes):
        _text(pdf, 44, top - 39 - 14 * index, note, 9, MUTED)


def build_pdf(data):
    """Return charts using question totals and named responses grouped by role."""
    group_sizes = Counter()
    counts = {group: Counter() for group in GROUPS}
    for response in data["responses"]:
        group = response["group"]
        group_sizes[group] += 1
        if group != "unknown":
            for answer in response["answers"]:
                counts[group].update((answer["id"], option) for option in answer["options"])

    total = data["response_count"]
    series = [
        ("overall", "Overall", total, NAVY),
        ("junior", GROUPS["junior"], group_sizes["junior"], BLUE),
        ("senior", GROUPS["senior"], group_sizes["senior"], TEAL),
        ("lead", GROUPS["lead"], group_sizes["lead"], PURPLE),
    ]
    sizes = [(label, denominator) for _, label, denominator, _ in series]
    sizes.extend([(GROUPS["unknown"], group_sizes["unknown"]), ("Earlier unnamed", data["private_count"])])

    output = BytesIO()
    width, height = landscape(letter)
    pdf = Canvas(output, pagesize=(width, height))
    pdf.setTitle("Developer workflow survey - results")
    pdf.setSubject(CONFIDENTIAL)
    questions = data["questions"]
    page_count = (len(questions) + 1) // 2
    for start in range(0, len(questions), 2):
        _page_header(pdf, width, height, sizes)
        for offset, question in enumerate(questions[start:start + 2]):
            _question_chart(pdf, start + offset + 1, question, height - 147 - 211 * offset,
                            width - 64, series, counts)
        if start + 1 == len(questions):
            _method_panel(pdf, height - 358, width - 64, data["senior_years"])
        _line(pdf, 32, 41, width - 64)
        _text(pdf, 32, 25, "Percentages use column sample sizes. Role comparisons cover named responses with experience or a team lead designation.", 8, MUTED)
        _text(pdf, width - 70, 25, f"{start // 2 + 1} / {page_count}", 8, MUTED)
        pdf.showPage()
    pdf.save()
    return output.getvalue()
