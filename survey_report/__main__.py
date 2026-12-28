"""Command line: python -m survey_report [--country ...] [--carrier ...] [--slides ...]"""

import argparse
import logging
import re
import sys
from collections import Counter
from collections.abc import Iterable, Sequence
from datetime import datetime
from pathlib import Path

from survey_report.data import Config, DataError, Issue, SurveyData, load_config, load_data
from survey_report.deck import DYNAMIC_SLIDES, TABLE_ROWS, TemplateError, visible_slides, write_deck
from survey_report.metrics import MIN_RESPONSES, build_report, response_counts
from survey_report.summary import (
    CREATED,
    FAILED,
    SKIPPED,
    Gap,
    Result,
    find_gaps,
    unlisted_carriers,
    write_summary,
)

log = logging.getLogger("survey_report")

TITLE = "Executive Summary"
EXAMPLES = """examples:
  uv run python -m survey_report                                        every report
  uv run python -m survey_report --country Argentina                    one country
  uv run python -m survey_report --carrier "Test Carrier 01"            one carrier, every country
  uv run python -m survey_report --country Brazil --carrier "Test Carrier 01" --slides 9,11-16

Repeat --country or --carrier to select several. Names ignore upper and lower case.
"""


def parse_slides(text: str) -> list[int]:
    """Read '6,9,11-16'. A range skips static slides; naming one directly is an error."""
    chosen: set[int] = set()
    for part in text.split(","):
        match = re.fullmatch(r"\s*(\d+)\s*(?:-\s*(\d+)\s*)?", part)
        if match is None:
            raise argparse.ArgumentTypeError(f"'{part}' is not a slide number or range")
        first, last = int(match[1]), int(match[2] or match[1])
        found = [number for number in DYNAMIC_SLIDES if first <= number <= last]
        if not found:
            available = ", ".join(map(str, DYNAMIC_SLIDES))
            raise argparse.ArgumentTypeError(
                f"{part.strip()} has no dynamic slide. Dynamic slides: {available}"
            )
        chosen.update(found)
    return sorted(chosen)


def file_name(name: str) -> str:
    """Replace what Windows does not allow in a file or folder name."""
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name).rstrip(". ")


def select(
    available: Iterable[tuple[str, str]], countries: Sequence[str], carriers: Sequence[str]
) -> list[tuple[str, str]]:
    """Country and carrier pairs that match the options. An unknown name is an error."""
    pairs = sorted(available)
    for option, wanted, known in (
        ("country", countries, sorted({country for country, _ in pairs})),
        ("carrier", carriers, sorted({carrier for _, carrier in pairs})),
    ):
        folded = {name.casefold() for name in known}
        for name in wanted:
            if name.strip().casefold() not in folded:
                raise DataError(
                    f"No {option} '{name}' in the peer file. Available: {', '.join(known)}."
                )

    def matches(name: str, wanted: Sequence[str]) -> bool:
        return not wanted or name.casefold() in {item.strip().casefold() for item in wanted}

    chosen = [p for p in pairs if matches(p[0], countries) and matches(p[1], carriers)]
    if not chosen:
        raise DataError("The peer file has no report for that country and carrier together.")
    return chosen


def destinations(
    pairs: Iterable[tuple[str, str]], output: Path, slides: Sequence[int] | None
) -> dict[tuple[str, str], Path]:
    """File path of each deck. A deck of chosen slides never takes the full report's name."""
    suffix = f" (slides {', '.join(map(str, slides))})" if slides else ""
    paths: dict[tuple[str, str], Path] = {}
    owners: dict[str, tuple[str, str]] = {}
    for country, carrier in pairs:
        path = output / file_name(country) / f"{file_name(carrier)} - {TITLE}{suffix}.pptx"
        other = owners.setdefault(str(path).casefold(), (country, carrier))
        if other != (country, carrier):
            raise DataError(f"'{carrier}' and '{other[1]}' in {country} need the same file name.")
        paths[(country, carrier)] = path
    return paths


def _create(
    data: SurveyData,
    config: Config,
    pair: tuple[str, str],
    path: Path,
    slides: Sequence[int] | None,
) -> tuple[Result, list[Gap], list[Issue]]:
    """Create one deck. Any failure is recorded so that the other carriers still run."""
    country, carrier = pair
    responses, participants = response_counts(data, country, carrier)

    def result(status: str, reason: str = "", shown: int = 0) -> Result:
        return Result(country, carrier, status, reason, responses, participants, shown, path)

    def nothing(status: str, reason: str) -> tuple[Result, list[Gap], list[Issue]]:
        gap = Gap(country, carrier, (), "Whole report", "All slides", responses, reason)
        errors = [Issue(reason, country, carrier, "Error")] if status == FAILED else []
        return result(status, reason), [gap], errors

    try:
        report = build_report(data, country, carrier, config.sections)
        if report is None:
            reason = f"{responses} responses in {country}; {MIN_RESPONSES} are needed."
            return nothing(SKIPPED, reason)
        gaps = find_gaps(data, report, config.sections, config.survey_year, slides)
        shown = visible_slides(report, slides)
        if not shown:
            return result(SKIPPED, "The chosen slides have too few responses."), gaps, []
        write_deck(report, config, path, shown)
    except PermissionError:
        reason = "The file is open in another program. Close it and run again."
        return nothing(FAILED, reason)
    except Exception as error:
        log.debug("Details", exc_info=True)
        reason = f"{type(error).__name__}: {error}"
        return nothing(FAILED, reason)

    issues = []
    if len(report.practices) > TABLE_ROWS:
        text = f"{len(report.practices)} practice rows; check that slides 18, 20 and 21 still fit."
        issues.append(Issue(text, country, carrier))
    return result(CREATED, shown=len(shown)), gaps, issues


def _old_reports(results: Sequence[Result], output: Path) -> list[Issue]:
    """Full reports in the output folder that this run did not write."""
    written = {result.path for result in results if result.status == CREATED}
    owners = {result.path: (result.country, result.carrier) for result in results}
    return [
        Issue(f"An old report from an earlier run is still in place: {old}", *owners.get(old, ()))
        for old in sorted(set(output.glob(f"*/* - {TITLE}.pptx")) - written)
    ]


def run(
    config_path: Path,
    countries: Sequence[str] = (),
    carriers: Sequence[str] = (),
    slides: Sequence[int] | None = None,
) -> int:
    """Write the selected decks and the run summary. Return how many decks failed."""
    started = datetime.now()
    config = load_config(config_path)
    data = load_data(config)
    paths = destinations(select(data.peer_sets, countries, carriers), config.output, slides)

    results: list[Result] = []
    gaps: list[Gap] = []
    issues = [i for i in data.issues if not i.carrier or (i.country, i.carrier) in paths]
    if not carriers:
        wanted = {country.casefold() for country in countries}
        issues += [
            issue
            for issue in unlisted_carriers(data)
            if not wanted or issue.country.casefold() in wanted
        ]
    for pair, path in paths.items():
        result, missing, problems = _create(data, config, pair, path, slides)
        results.append(result)
        gaps += missing
        issues += problems
        detail = path if result.status == CREATED else result.reason
        log.info("%-8s %s / %s: %s", result.status, *pair, detail)
    if not (countries or carriers or slides):
        issues += _old_reports(results, config.output)

    options = {
        "Countries": ", ".join(countries) or "All",
        "Carriers": ", ".join(carriers) or "All",
        "Slides": ", ".join(map(str, slides)) if slides else "All",
    }
    summary = write_summary(config, started, options, results, gaps, issues)
    totals = Counter(result.status for result in results)
    log.info(
        "%d created, %d skipped, %d failed. %d issues to check.",
        *(totals[status] for status in (CREATED, SKIPPED, FAILED)),
        len(issues),
    )
    log.info("Run summary: %s", summary)
    return totals[FAILED]


def main(arguments: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="python -m survey_report",
        description="Create carrier executive summary decks, one per carrier per country.",
        epilog=EXAMPLES,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--country", action="append", default=[], help="only this country")
    parser.add_argument("--carrier", action="append", default=[], help="only this carrier")
    parser.add_argument(
        "--slides",
        type=parse_slides,
        metavar="LIST",
        help="only these template slides, such as 9,11-16; saved as a separate file",
    )
    parser.add_argument("--config", type=Path, default=Path("config.yaml"), help="settings file")
    options = parser.parse_args(arguments)

    logging.basicConfig(level=logging.INFO, format="%(message)s", stream=sys.stdout)
    try:
        failed = run(options.config, options.country, options.carrier, options.slides)
    except (DataError, TemplateError) as error:
        log.error("Stopped: %s", error)
        return 2
    except PermissionError as error:
        log.error("Stopped: %s is open in another program. Close it and run again.", error.filename)
        return 2
    except FileNotFoundError as error:
        log.error("Stopped: %s was not found.", error.filename)
        return 2
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
