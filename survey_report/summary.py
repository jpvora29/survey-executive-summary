"""The Excel summary of a run. It names peers, so it is for internal use only."""

from collections.abc import Callable, Collection, Iterable, Mapping, Sequence
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import cast

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from survey_report.data import (
    NOT_SPECIFIED,
    Config,
    Issue,
    SurveyData,
    count_responses,
    is_excluded,
)
from survey_report.metrics import (
    ALL_LINES,
    CLAIMS_PRACTICE,
    MIN_RESPONSES,
    OVERALL,
    PracticeRow,
    Report,
)

CREATED, SKIPPED, FAILED = "Created", "Skipped", "Failed"
STATUS_COLORS = {CREATED: "DFECD7", SKIPPED: "FFF3DA", FAILED: "F4C7C3"}
ALL_TABLES = (18, 20, 21)
CLAIMS_PROFESSIONALS_SLIDE = 14


@dataclass(frozen=True)
class Result:
    country: str
    carrier: str
    status: str
    reason: str
    responses: int
    participants: int
    slides: int
    path: Path


@dataclass(frozen=True)
class Gap:
    """A part of a report that was left out or left blank."""

    country: str
    carrier: str
    slides: tuple[int, ...]
    part: str
    item: str
    responses: int | None
    reason: str


# Slides, part, item, responses, reason
AddGap = Callable[[Iterable[int], str, str, int | None, str], None]


def _scored(rows: pd.DataFrame) -> int:
    return count_responses(rows[rows["Score"].notna()])


def _reason(responses: int, what: str = "scored response") -> str:
    if responses == 0:
        return f"No {what}s."
    plural = "" if responses == 1 else "s"
    return f"Only {responses} {what}{plural}; {MIN_RESPONSES} are needed."


def unlisted_carriers(data: SurveyData) -> list[Issue]:
    """Carriers with enough responses that get no report, because they have no peer list."""
    counts = data.current.groupby(["SurveyCountry", "Carrier"])["ResponseID"].nunique()
    issues = []
    for pair, count in counts.items():
        country, carrier = map(str, cast(tuple[str, str], pair))
        listed = (country, carrier) in data.peer_sets or carrier == NOT_SPECIFIED
        if count >= MIN_RESPONSES and not listed:
            text = (
                f"No report: {count} responses, but the peer file has no row for this carrier "
                "in this country."
            )
            issues.append(Issue(text, country, carrier))
    return issues


def find_gaps(
    data: SurveyData,
    report: Report,
    sections: Mapping[int, str],
    year: int,
    requested: Collection[int] | None,
) -> list[Gap]:
    """What the report does not show, and why. `requested` limits it to those slides."""
    in_country = data.current[data.current["SurveyCountry"] == report.country]
    peers = data.peer_sets[(report.country, report.carrier)]
    group = in_country[in_country["Carrier"].isin(peers)]
    own = group[group["Carrier"] == report.carrier]
    gaps: list[Gap] = []

    def add(
        slides: Iterable[int], part: str, item: str, responses: int | None, reason: str
    ) -> None:
        kept = tuple(s for s in slides if requested is None or s in requested)
        if kept:
            gaps.append(Gap(report.country, report.carrier, kept, part, item, responses, reason))

    overall = report.score_slides.get(9)
    if overall is None:
        add([9], "Whole slide", "Overall results", _scored(own), _reason(_scored(own)))
    for slide, section in sections.items():
        rows = own[own["Section"] == section]
        count = _scored(rows)
        content = report.score_slides.get(slide)
        if content is None:
            reason = _reason(count)
            if count >= MIN_RESPONSES:
                reason = f"No attribute has {MIN_RESPONSES} scored responses."
            missing_from_overall = overall is not None and section not in overall.items
            add([9, slide] if missing_from_overall else [slide], "Section", section, count, reason)
            continue
        listed = set(group.loc[(group["Section"] == section) & ~is_excluded(group), "Attribute"])
        for attribute in sorted(listed - set(content.items), key=str.casefold):
            count = _scored(rows[rows["Attribute"] == attribute])
            add([slide], "Attribute", f"{section}: {attribute}", count, _reason(count))

    _add_practice_gaps(add, report, sections, group, own, year)
    return gaps


def _add_practice_gaps(
    add: AddGap,
    report: Report,
    sections: Mapping[int, str],
    group: pd.DataFrame,
    own: pd.DataFrame,
    year: int,
) -> None:
    shown = {row.name for row in report.practices}
    for practice in sorted(set(group["SurveyPractice"]) - shown, key=str.casefold):
        if practice.casefold() == CLAIMS_PRACTICE:
            continue  # Never has a row, by design
        count = count_responses(own[own["SurveyPractice"] == practice])
        add(ALL_TABLES, "Practice row", practice, count, _reason(count, "response"))

    has_prior = report.practices[-1].yoy_responses is not None  # The last row is All Lines
    if not has_prior:
        reason = f"No {year - 1} responses, so every YoY and rank change shows '-'."
        add(ALL_TABLES, "YoY and rank change", "All rows", None, reason)
    for row in report.practices:
        rows = own if row.name == ALL_LINES else own[own["SurveyPractice"] == row.name]
        _add_cell_gaps(add, row, sections, rows, year, has_prior)


def _add_cell_gaps(
    add: AddGap,
    row: PracticeRow,
    sections: Mapping[int, str],
    rows: pd.DataFrame,
    year: int,
    has_prior: bool,
) -> None:
    no_prior = f"No {year - 1} score to compare with, so it shows '-'."
    if row.yoy_responses is None and row.name != ALL_LINES and has_prior:
        reason = f"No {year - 1} responses in this practice, so the row shows '-'."
        add(ALL_TABLES, "YoY and rank change", row.name, None, reason)
    for slide, section in ((None, OVERALL), *sections.items()):
        # Slides 18 and 20 have no Claims Professionals column.
        tables = (21,) if slide == CLAIMS_PROFESSIONALS_SLIDE else ALL_TABLES
        item = f"{row.name}: {section}"
        cell = row.cells.get(section)
        if cell is None:
            count = _scored(rows if section == OVERALL else rows[rows["Section"] == section])
            add(tables, "Table cell", item, count, _reason(count))
        elif cell.yoy is None and row.yoy_responses is not None:
            add(tables, "YoY and rank change", item, None, no_prior)


def _write_sheet(
    sheet: Worksheet,
    headings: Sequence[str],
    widths: Sequence[int],
    rows: Iterable[Sequence[object]],
) -> None:
    sheet.append(list(headings))
    for values in rows:
        sheet.append(list(values))
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="000F47")
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    for line in sheet.iter_rows():
        for cell in line:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions


def write_summary(
    config: Config,
    started: datetime,
    options: Mapping[str, str],
    results: Sequence[Result],
    gaps: Sequence[Gap],
    issues: Sequence[Issue],
) -> Path:
    """Write a new workbook for every run, so that earlier summaries are kept."""
    book = Workbook()
    carriers = book.active
    assert isinstance(carriers, Worksheet)
    carriers.title = "Carriers"

    def count(entries: Iterable[Gap | Issue], result: Result) -> int:
        pair = (result.country, result.carrier)
        return sum((entry.country, entry.carrier) == pair for entry in entries)

    _write_sheet(
        carriers,
        ["Country", "Carrier", "Status", "Reason", "Responses", "Country participants",
         "Slides in deck", "Parts not populated", "Issues", "File"],
        [16, 32, 11, 44, 12, 14, 11, 14, 9, 70],
        (
            (r.country, r.carrier, r.status, r.reason, r.responses, r.participants, r.slides,
             count(gaps, r), count(issues, r),
             str(r.path.relative_to(config.output)) if r.status == CREATED else "")
            for r in results
        ),
    )  # fmt: skip
    for row in carriers.iter_rows(min_row=2, min_col=3, max_col=3):
        row[0].fill = PatternFill("solid", fgColor=STATUS_COLORS[str(row[0].value)])

    _write_sheet(
        book.create_sheet("Not populated"),
        ["Country", "Carrier", "Slides", "Part", "Item", "Responses", "Why"],
        [16, 32, 12, 21, 58, 12, 62],
        (
            (g.country, g.carrier, ", ".join(map(str, g.slides)), g.part, g.item, g.responses,
             g.reason)
            for g in gaps
        ),
    )  # fmt: skip
    ordered = sorted(issues, key=lambda issue: (issue.severity, issue.country, issue.carrier))
    _write_sheet(
        book.create_sheet("Issues"),
        ["Severity", "Country", "Carrier", "Issue"],
        [11, 16, 32, 110],
        ((i.severity, i.country or "All", i.carrier or "All", i.message) for i in ordered),
    )
    statuses = [result.status for result in results]
    _write_sheet(
        book.create_sheet("Run details"),
        ["Setting", "Value"],
        [24, 90],
        [
            ("Note", "Internal use only. This file names peers; do not send it to carriers."),
            ("Run started", f"{started:%Y-%m-%d %H:%M:%S}"),
            *options.items(),
            *((status, statuses.count(status)) for status in (CREATED, SKIPPED, FAILED)),
            ("Survey year", config.survey_year),
            ("Survey file", str(config.survey)),
            ("Prior-year file", str(config.prior_survey or "None")),
            ("Peer file", str(config.peers)),
            ("Template", str(config.template)),
        ],
    )
    config.output.mkdir(parents=True, exist_ok=True)
    path = config.output / f"Run Summary (internal) {started:%Y-%m-%d %H-%M-%S}.xlsx"
    book.save(path)
    return path
