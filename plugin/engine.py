"""Detect broken vertical formula patterns using relative reference translation."""

from openpyxl import load_workbook, Workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from pathlib import Path


def inspect_grid(rows: list[list], sheet: str = "Sheet1") -> dict[str, object]:
    """Audit raw worksheet rows with formulas starting with =. Row one maps to Excel row 1."""
    if sum(map(len, rows)) > 500000:
        raise ValueError("Limit the sheet to 500000 cells")
    issues = []

    def translate(value, origin, target):
        if isinstance(value, str) and value.startswith("="):
            try:
                return Translator(value, origin=origin).translate_formula(target)
            except Exception:
                return None

    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            c = get_column_letter(j + 1)
            cell = f"{c}{i + 1}"
            issue = dict(sheet=sheet, cell=cell)
            if isinstance(value, str) and (
                "#REF!" in value or value in ("#DIV/0!", "#VALUE!", "#N/A", "#NAME?")
            ):
                issues.append(dict(**issue, kind="error_reference"))
                continue
            if not 0 < i < len(rows) - 1 or j >= min(
                len(rows[i - 1]), len(rows[i + 1])
            ):
                continue
            a = translate(rows[i - 1][j], c + str(i), cell)
            b = translate(rows[i + 1][j], c + str(i + 2), cell)
            if a and a == b and value != a:
                kind = (
                    "missing"
                    if value is None
                    else "inconsistent"
                    if str(value).startswith("=")
                    else "hardcoded"
                )
                issues.append(
                    dict(
                        **issue,
                        kind=kind,
                        suggested=a,
                        neighbors=[c + str(i), c + str(i + 2)],
                    )
                )
    return dict(sheet=sheet, findings=issues)


def main(args):
    if len(args) not in [1, 3] or (len(args) == 3 and args[1] != "--review"):
        raise ValueError("BOOK.xlsx [--review NEW.xlsx]")
    book = load_workbook(args[0], data_only=False, read_only=True, keep_links=False)
    findings = []
    try:
        for sheet in book:
            if (sheet.max_row or 0) * (sheet.max_column or 0) > 500000:
                raise ValueError("Sheet too large")
            findings.extend(
                inspect_grid([list(row) for row in sheet.values], sheet.title)[
                    "findings"
                ]
            )
    finally:
        book.close()
    if len(args) == 3:
        review = Workbook()
        page = review.active
        page.title = "Review"
        page.append(
            [
                "Worksheet",
                "Cell",
                "Finding",
                "Suggested formula (text)",
                "Supporting neighbors",
            ]
        )
        for f in findings:
            neighbors = ", ".join(f["neighbors"]) if f.get("neighbors") else ""
            page.append([f["sheet"], f["cell"], f["kind"], f.get("suggested"), neighbors])
            for cell in page[page.max_row]:
                cell.data_type = "s"
        for col, width in zip("ABCDE", [28, 12, 24, 60, 24]):
            page.column_dimensions[col].width = width
        page.freeze_panes = "A2"
        with Path(args[2]).open("xb") as out:
            review.save(out)
    return dict(findings=findings, count=len(findings))


TOOLS = [inspect_grid]
