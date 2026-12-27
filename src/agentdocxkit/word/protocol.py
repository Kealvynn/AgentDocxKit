"""Validated desktop response types. Reject inconsistent results before publication."""

import json
from typing import Literal, NotRequired, TypedDict

PROTOCOL = 3


class WordUnavailable(TypedDict):
    status: Literal["error", "skipped"]
    reason: str


class Refreshed(TypedDict):
    cleanup_warning: NotRequired[str]
    status: Literal["passed"]
    pages: int
    reference_fields: int
    toc_page_references: int
    other_page_references: int
    reference_updates: int
    pagination_passes: int
    sequence_fields: int
    tables_of_contents: int
    output: NotRequired[str]


class HeadingEntry(TypedDict):
    title: str
    level: int
    style: str
    toc: bool
    start: int
    number: str | None
    page: int
    display_page: int
    source: NotRequired[str | None]


class TocEntry(TypedDict):
    text: str
    display_page: int


class WordSection(TypedDict):
    title: str
    page: int
    end_page: int
    pages: int


class WordIssue(TypedDict):
    code: str
    severity: NotRequired[Literal["warning", "error"]]
    source: NotRequired[str | None]
    path: NotRequired[str]
    line: NotRequired[int]
    page: NotRequired[int]
    display_page: NotRequired[int]
    heading: NotRequired[str]
    headings: NotRequired[int]
    expected: NotRequired[int]
    actual: NotRequired[int]
    min: NotRequired[int]
    max: NotRequired[int]


class WordLayout(TypedDict):
    status: Literal["passed", "failed"]
    pages: int
    section_start_pages: list[int]
    body_start_page: int
    paragraphs_checked: int
    tables_checked: int
    captions_checked: int
    headings: list[HeadingEntry]
    front_headings: list[HeadingEntry]
    sections: list[WordSection]
    toc_entries: list[TocEntry]
    issues: list[WordIssue]


LayoutResult = WordLayout | WordUnavailable
RefreshResult = Refreshed | WordUnavailable


def parse_response(raw: str, operation: str) -> dict:
    """Validate the private Word wire format before using or publishing results."""
    data = json.loads(raw)
    if not isinstance(data, dict) or type(data.get("protocol")) is not int or data["protocol"] != PROTOCOL:
        raise ValueError("Missing or incompatible Word response protocol version")
    if data.get("operation") != operation or operation not in ("audit", "refresh"):
        raise ValueError("Unexpected Word operation in response")
    del data["protocol"], data["operation"]

    def require(record, **fields):
        for key, kind in fields.items():
            if not isinstance(record, dict) or type(record.get(key)) is not kind:
                raise ValueError(f"Missing or mistyped Word response field: {key}")
            if kind is int and record[key] < 0:
                raise ValueError(f"Invalid numeric Word response field: {key}")

    status = data.get("status")
    if status in ("error", "skipped"):
        require(data, reason=str)
        if not data["reason"].strip():
            raise ValueError("Word supplied no failure reason")
        return data
    if status != "passed" and not (operation == "audit" and status == "failed"):
        raise ValueError("Invalid Word response status")
    require(data, pages=int)
    if not data["pages"]:
        raise ValueError("Invalid Word page count")
    if operation == "refresh":
        require(
            data,
            reference_fields=int,
            sequence_fields=int,
            tables_of_contents=int,
            toc_page_references=int,
            other_page_references=int,
            reference_updates=int,
            pagination_passes=int,
        )
        if not 2 <= data["pagination_passes"] <= 4:
            raise ValueError("Invalid Word pagination stability count")
        return data

    require(
        data,
        section_start_pages=list,
        body_start_page=int,
        paragraphs_checked=int,
        tables_checked=int,
        captions_checked=int,
        headings=list,
        front_headings=list,
        sections=list,
        toc_entries=list,
        issues=list,
    )
    starts = data["section_start_pages"]
    if (
        not starts
        or starts[0] != 1
        or any(type(page) is not int or not 1 <= page <= data["pages"] for page in starts)
        or starts != sorted(starts)
    ):
        raise ValueError("Invalid physical start page for Word section")
    if not 1 <= data["body_start_page"] <= data["pages"]:
        raise ValueError("Invalid Word body start page")
    for heading in data["headings"] + data["front_headings"]:
        require(heading, title=str, level=int, style=str, toc=bool, start=int, page=int, display_page=int)
        if not 1 <= heading["page"] <= data["pages"] or not 1 <= heading["level"] <= 9:
            raise ValueError("Invalid physical page or level for Word heading")
        if not isinstance(heading.get("source"), (str, type(None))):
            raise ValueError("Invalid Word heading source")
        if "number" not in heading or not isinstance(heading["number"], (str, type(None))):
            raise ValueError("Invalid Word heading number")
    for entry in data["toc_entries"]:
        require(entry, text=str, display_page=int)
    for section in data["sections"]:
        require(section, title=str, page=int, end_page=int, pages=int)
        if (
            not 1 <= section["page"] <= section["end_page"] <= data["pages"]
            or section["pages"] != section["end_page"] - section["page"] + 1
        ):
            raise ValueError("Word chapter page range disagrees with page count")
    for issue in data["issues"]:
        require(issue, code=str)
        if not issue["code"] or issue.get("severity", "error") not in ("warning", "error"):
            raise ValueError("Invalid Word diagnostic")
        if not isinstance(issue.get("source"), (str, type(None))):
            raise ValueError("Invalid Word diagnostic source")
        for key in ("page", "end_page", "object_page"):
            if key in issue:
                require(issue, **{key: int})
                if not 1 <= issue[key] <= data["pages"]:
                    raise ValueError(f"Invalid physical page in Word diagnostic: {key}")
    if (status == "failed") != any(i.get("severity") != "warning" for i in data["issues"]):
        raise ValueError("Word status disagrees with diagnostics")
    return data
