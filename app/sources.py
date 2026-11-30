"""Story sources. Excel/CSV now; Jira and Confluence connectors plug in here next."""
import csv
import io

from openpyxl import load_workbook

# Header aliases (lower-cased) -> canonical field
HEADER_ALIASES = {
    "key": "key", "id": "key", "issue key": "key", "story id": "key", "story key": "key",
    "title": "title", "summary": "title", "story": "title", "user story": "title", "name": "title",
    "description": "description", "details": "description", "story description": "description",
    "acceptance criteria": "acceptance_criteria", "acceptance_criteria": "acceptance_criteria",
    "ac": "acceptance_criteria", "criteria": "acceptance_criteria",
}


def _rows_from_xlsx(data: bytes) -> list[list]:
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    return [list(r) for r in wb.active.iter_rows(values_only=True)]


def _rows_from_csv(data: bytes) -> list[list]:
    text = data.decode("utf-8-sig", errors="replace")
    return list(csv.reader(io.StringIO(text)))


def parse_stories_file(filename: str, data: bytes) -> list[dict]:
    name = filename.lower()
    if name.endswith((".xlsx", ".xlsm")):
        rows = _rows_from_xlsx(data)
    elif name.endswith(".csv"):
        rows = _rows_from_csv(data)
    else:
        raise ValueError("Upload a .xlsx or .csv file.")
    if not rows:
        return []

    header = [HEADER_ALIASES.get(str(h or "").strip().lower()) for h in rows[0]]
    if "title" not in header and "description" not in header:
        raise ValueError(
            "Couldn't find a Title/Summary or Description column. "
            "Expected headers like: Key, Summary, Description, Acceptance Criteria."
        )

    stories = []
    for row in rows[1:]:
        rec = {"key": "", "title": "", "description": "", "acceptance_criteria": ""}
        for field, value in zip(header, row):
            if field and value is not None:
                rec[field] = str(value).strip()
        if rec["title"] or rec["description"]:
            rec["title"] = rec["title"] or rec["description"][:80]
            stories.append(rec)
    return stories
