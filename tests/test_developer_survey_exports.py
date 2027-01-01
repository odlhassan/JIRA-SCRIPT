import json
from collections import Counter
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfReader

from developer_survey_exports import CONFIDENTIAL, build_pdf, build_xlsx


def sample_data():
    config = Path(__file__).resolve().parents[1] / "developer_survey" / "questions.json"
    questions = json.loads(config.read_text(encoding="utf-8"))
    selections = Counter()
    rows = []
    for index, (group, years, lead) in enumerate(
        [
            ("junior", 2.5, False),
            ("junior", 0, False),
            ("senior", 6, False),
            ("senior", 8, False),
            ("lead", 1, True),
            ("unknown", None, False),
        ]
    ):
        answers = []
        for question in questions:
            labels = [option["label"] if isinstance(option, dict) else option for option in question["options"]]
            options = [labels[index % len(labels)]]
            note = ""
            if question["id"] == "strategy" and index == 0:
                options = ["Other"]
                note = '=HYPERLINK("https://example.test","private text marker")'
            if question["id"] == "naming" and index == 0:
                options = [labels[0], labels[2], "Other"]
                note = "Example of a response with multiple branch-naming conventions."
            answers.append({"id": question["id"], "options": options, "other": note})
            selections.update((question["id"], option) for option in options)
        rows.append({
            "id": f"synthetic-id-{index}",
            "name": f"=2+2 synthetic employee {index}" if index == 0 else f"Synthetic Employee {index}",
            "group": group,
            "years": years,
            "lead": lead,
            "answers": answers,
        })

    earlier_unnamed = 2
    aggregates = []
    for question in questions:
        labels = [option["label"] if isinstance(option, dict) else option for option in question["options"]]
        selections[question["id"], labels[0]] += earlier_unnamed
        aggregates.append({
            "id": question["id"],
            "question": question["question"],
            "multi": bool(question.get("multi")),
            "options": [
                {"label": label, "count": selections[question["id"], label]}
                for label in labels
            ],
        })
    return {
        "response_count": len(rows) + earlier_unnamed,
        "private_count": earlier_unnamed,
        "senior_years": 5,
        "questions": aggregates,
        "responses": rows,
    }


def test_detailed_workbook_retains_all_named_choices_and_other_text():
    data = sample_data()
    workbook = load_workbook(BytesIO(build_xlsx(data)))
    sheet = workbook["Named responses"]

    assert workbook.properties.description == CONFIDENTIAL
    assert sheet.freeze_panes == "D9"
    assert sheet.auto_filter.ref == "B8:Y14"
    assert sheet.max_row == 8 + len(data["responses"])
    assert "8 total responses include 6 named and 2 earlier unnamed" in sheet["B6"].value
    assert "after employees confirm their saved answers" in sheet["B6"].value
    column_headers = [cell.value for cell in sheet[8] if cell.value]
    for question in data["questions"]:
        assert any(label.endswith(question["question"]) for label in column_headers)

    first = data["responses"][0]
    assert sheet["B9"].value == first["name"]
    assert sheet["B9"].data_type == "s"
    assert sheet["D9"].value == 2.5
    assert sheet["D9"].data_type == "n"
    assert sheet["D10"].value == 0
    assert sheet["D14"].value is None
    assert sheet["C14"].value == "Experience missing"
    assert sheet["E13"].value == "Yes"
    assert sheet["G9"].value == "Other"
    assert sheet["H9"].value == first["answers"][0]["other"]
    assert sheet["H9"].data_type == "s"
    assert sheet["H9"].hyperlink is None
    assert sheet["I9"].value == "Feature name\nSpecific functionality name\nOther"
    assert sheet["I9"].alignment.wrap_text
    assert sheet["J9"].value == first["answers"][1]["other"]
    assert all(cell.data_type != "f" for row in sheet for cell in row)


def test_pdf_contains_aggregate_counts_and_role_shares_without_detailed_data():
    data = sample_data()
    reader = PdfReader(BytesIO(build_pdf(data)))
    pages = [page.extract_text() for page in reader.pages]
    text = "\n".join(pages)

    assert len(pages) == 6
    assert reader.metadata.subject == CONFIDENTIAL
    for index, question in enumerate(data["questions"], 1):
        assert f"Q{index:02d}" in text
        assert question["question"] in text
    for expected in ("Overall (n=8)", "Junior (n=2)", "Senior (n=2)", "Team lead (n=1)"):
        assert expected in pages[0]
    assert "3  (37.5%)" in pages[0]
    assert "1  (50%)" in pages[0]
    assert "1  (100%)" in pages[0]
    assert "Experience missing" in text
    assert "Earlier unnamed" in text
    assert "named responses with experience or a team lead designation" in text
    assert "until employees confirm their saved answers" in text
    assert "under 5 years" in text
    assert "more than 100%" in text
    for private_value in ("synthetic-id", "synthetic employee", "Synthetic Employee", "private text marker"):
        assert private_value not in text


def test_empty_exports_keep_question_structure_and_do_not_show_zero_denominator_percentages():
    data = sample_data()
    data.update(response_count=0, private_count=0, responses=[])
    for question in data["questions"]:
        for option in question["options"]:
            option["count"] = 0

    sheet = load_workbook(BytesIO(build_xlsx(data))).active
    assert sheet.max_row == 8
    assert sheet.auto_filter.ref == "B8:Y8"
    reader = PdfReader(BytesIO(build_pdf(data)))
    text = reader.pages[0].extract_text()
    assert "Overall (n=0)" in text
    assert "n/a" in text
    assert "(0%)" not in text
