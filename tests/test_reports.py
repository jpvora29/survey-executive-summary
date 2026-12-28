"""End-to-end checks: run on the made-up test data and read the finished decks back."""

import io
import zipfile
from decimal import ROUND_HALF_UP, Decimal
from fractions import Fraction
from pathlib import Path
from statistics import quantiles
from typing import Any

import pandas as pd
import pytest
import yaml
from openpyxl import load_workbook
from pptx import Presentation

from survey_report.__main__ import destinations, file_name, main, parse_slides
from survey_report.data import DataError
from survey_report.deck import write_deck
from survey_report.metrics import build_report

ROOT = Path(__file__).parent.parent


def read_raw(year: int) -> pd.DataFrame:
    """The survey file without the two attributes that the reports leave out."""
    raw = pd.read_csv(ROOT / "test_data" / f"{year} Processed Data.csv")
    left_out = raw["Attribute"].isin(["Global Capabilities", "Global Service Standards"])
    assert left_out.any()
    return raw[~left_out]


FULL = {
    "Argentina": ["01", "02", "03", "05", "07 A_B"],
    "Brazil": ["01", "02", "07 A_B"],
}
ARGENTINA_01 = "Argentina/Test Carrier 01 - Executive Summary.pptx"


def write_config(folder: Path) -> Path:
    settings = yaml.safe_load((ROOT / "config.yaml").read_text(encoding="utf-8"))
    settings["files"] = {name: str(ROOT / path) for name, path in settings["files"].items()}
    settings["files"]["output"] = str(folder / "output")
    path = folder / "config.yaml"
    path.write_text(yaml.safe_dump(settings), encoding="utf-8")
    return path


def decks(folder: Path) -> list[str]:
    output = folder / "output"
    return sorted(path.relative_to(output).as_posix() for path in output.rglob("*.pptx"))


@pytest.fixture(scope="module")
def batch(tmp_path_factory: pytest.TempPathFactory) -> Path:
    folder = tmp_path_factory.mktemp("batch")
    assert main(["--config", str(write_config(folder))]) == 0
    return folder


def package_text(path: Path) -> str:
    """All text in a deck, including the workbooks behind its charts."""
    parts = []
    with zipfile.ZipFile(path) as package:
        for name in package.namelist():
            content = package.read(name)
            if name.endswith((".xml", ".rels")):
                utf16 = content[:2] in (b"\xff\xfe", b"\xfe\xff")
                parts.append(content.decode("utf-16" if utf16 else "utf-8"))
            elif name.endswith(".xlsx"):
                for sheet in load_workbook(io.BytesIO(content)):
                    parts += [str(v) for row in sheet.iter_rows(values_only=True) for v in row]
    return "\n".join(parts)


def charts(path: Path, slide: int) -> list[Any]:
    shapes = Presentation(str(path)).slides[slide - 1].shapes
    return [shape.chart for shape in shapes if shape.has_chart]


def table(path: Path, slide: int) -> list[list[str]]:
    # Count from the end, because a hidden score slide moves the later ones forward.
    shapes = list(Presentation(str(path)).slides)[slide - 28].shapes
    grids = [shape.table for shape in shapes if shape.has_table]
    return [[c.text for c in row.cells] for row in max(grids, key=lambda g: len(g.columns)).rows]


def test_batch_creates_the_expected_country_folders(batch: Path) -> None:
    expected = [
        f"{country}/Test Carrier {number} - Executive Summary.pptx"
        for country, numbers in FULL.items()
        for number in numbers
    ]
    assert decks(batch) == expected
    assert sorted(p.name for p in (batch / "output").iterdir() if p.is_dir()) == [
        "Argentina",
        "Brazil",
    ]


def test_no_deck_leaks_peers_emails_authors_or_placeholders(batch: Path) -> None:
    for name in decks(batch):
        text = package_text(batch / "output" / name)
        own = name.split("/")[1][:15]
        others = {f"Test Carrier {number:02d}" for number in range(1, 9)} - {own}
        banned = {
            *others,
            "@example.com",
            "SAMPLE CARRIER",
            "arrier Name*",
            "arrier name*",
            "XX",
            "**",
        }
        assert not {word for word in banned if word in text}, name
        with zipfile.ZipFile(batch / "output" / name) as package:
            private = ("uthors", "thumbnail")
            assert not [part for part in package.namelist() if any(p in part for p in private)]
            assert b"Jash" not in package.read("docProps/core.xml")


def test_deck_numbers_match_the_raw_files(batch: Path) -> None:
    """Recalculate from the CSV with separate code, then compare with what the slides show."""
    raw = read_raw(2026)
    raw = raw[raw["SurveyCountry"] == "Argentina"]
    raw["Carrier"] = raw["Carrier"].str.strip().str.title()
    own = raw[raw["Carrier"] == "Test Carrier 01"]
    peers = raw[raw["Carrier"] != "Test Carrier 08"]
    deck = batch / "output" / ARGENTINA_01

    slide9 = {chart.plots[0].series[0].name: chart for chart in charts(deck, 9)}
    means = peers.groupby("Carrier")["Score"].mean()
    expected = [own["Score"].mean(), means.max(), peers["Score"].mean(), means.min()]
    assert list(slide9["Score"].plots[0].series[0].values) == pytest.approx(expected, abs=0.0501)

    lines = slide9["Test Carrier 01"].plots[0]
    for index, section in enumerate(lines.categories):
        shown = [series.values[index] for series in lines.series]
        part = peers[peers["Section"] == section]
        means = part.groupby("Carrier")["Score"].mean()
        assert shown == pytest.approx(
            [means["Test Carrier 01"], means.max(), part["Score"].mean(), means.min()], abs=0.0501
        )

    practices = charts(deck, 6)[0].plots[0]
    for name, count, average in zip(
        practices.categories, *(series.values for series in practices.series), strict=True
    ):
        if name != "Others":
            assert count == own.loc[own["SurveyPractice"] == name, "ResponseID"].nunique()
            present = peers[peers["SurveyPractice"] == name]
            total, carriers = present["ResponseID"].nunique(), present["Carrier"].nunique()
            assert average == pytest.approx(total / carriers, abs=0.501)
    assert sum(practices.series[0].values) == 140

    slide6 = package_text(deck)
    assert f"{raw['ResponseID'].nunique()} Total Survey Participants" in slide6
    assert slide6.count("Total Survey Participants") == 1

    totals = raw.groupby("SurveyPractice")["ResponseID"].nunique()
    top = own.groupby("SurveyPractice")["ResponseID"].nunique().sort_values().index[-1]
    share = 100 * own.loc[own["SurveyPractice"] == top, "ResponseID"].nunique() / totals[top]
    present = peers[peers["SurveyPractice"] == top]
    average = present["ResponseID"].nunique() / present["Carrier"].nunique()
    assert f"Footprint {share:.1f}%" in slide6
    assert f"Peer Average: {100 * average / totals[top]:.1f}%" in slide6

    checked = set()
    for chart in charts(deck, 7):
        bars, line = chart.plots[0].series[0].values, chart.plots[1].series[0].values
        names = list(chart.plots[0].categories)
        column = next(
            c
            for c in ("SurveyRole", "SurveySegment", "Level5Descr")
            if set(names) - {"Others", "Not specified"} <= set(peers[c])
        )
        checked.add(column)
        if column == "Level5Descr":
            offices = own.groupby(column)["ResponseID"].nunique().sort_values(ascending=False)
            assert len(names) == min(5, peers[column].nunique())
            assert list(bars)[: len(offices)] == list(offices)[:5]
        for name, count, average in zip(names, bars, line, strict=True):
            if name in {"Others", "Not specified"}:
                continue
            present = peers[peers[column] == name]
            assert count == own.loc[own[column] == name, "ResponseID"].nunique()
            expected_average = present["ResponseID"].nunique() / present["Carrier"].nunique()
            assert average == pytest.approx(expected_average, abs=0.501)
    assert len(checked) == 3

    last = table(deck, 18)[-1]
    assert last[:3] == ["All Lines", str(raw["ResponseID"].nunique()), "140"]
    assert last[3] == "+20"
    assert float(last[4]) == pytest.approx(own["Score"].mean(), abs=0.0501)


def test_left_out_attributes_appear_nowhere(batch: Path) -> None:
    for slide, left_out in ((11, "Global Capabilities"), (13, "Global Service Standards")):
        for name in decks(batch):
            for chart in charts(batch / "output" / name, slide):
                assert left_out not in list(chart.plots[0].categories)
    gaps = summary(batch)["Not populated"]
    assert not [gap for gap in gaps if "Global" in str(gap["Item"])]


def test_practice_tables_match_the_raw_files_exactly(batch: Path) -> None:
    """Every score, arrow and rank on slides 18, 20 and 21, recalculated separately."""
    frames = {}
    for year in (2025, 2026):
        frame = read_raw(year)
        frame["Carrier"] = frame["Carrier"].str.strip().str.title()
        in_scope = (frame["SurveyCountry"] == "Argentina") & (frame["Carrier"] != "Test Carrier 08")
        frames[year] = frame[in_scope]
    sections = [
        "",
        "Underwriting",
        "Client Focus",
        "Policy Administration",
        "Claims - Claims Professionals",
        "Claims - Non-Claims Professionals",
        "Loss Control",
    ]

    def means(year: int, practice: str, section: str) -> dict[str, Fraction]:
        rows = frames[year].dropna(subset="Score")
        if practice != "All Lines":
            rows = rows[rows["SurveyPractice"] == practice]
        if section:
            rows = rows[rows["Section"] == section]
        return {
            str(name): Fraction(int(scores.sum()), len(scores))
            for name, scores in rows.groupby("Carrier")["Score"]
        }

    for number in ("02", "07 A/B"):
        carrier = f"Test Carrier {number}"
        deck = batch / "output" / "Argentina" / f"{file_name(carrier)} - Executive Summary.pptx"
        slides = {slide: table(deck, slide) for slide in (18, 20, 21)}
        assert slides[18] == slides[20]
        assert [row[0] for row in slides[18]] == [row[0] for row in slides[21]]
        assert len(slides[18]) > 3
        for scores, ranks in zip(slides[18][1:], slides[21][1:], strict=True):
            for position, section in enumerate(sections):
                now, before = (means(year, scores[0], section) for year in (2026, 2025))
                shown = ranks[1 + 2 * position : 3 + 2 * position]
                if not shown[0]:
                    continue
                own = now[carrier]
                rank = 1 + sum(value > own for value in now.values())
                change = "-"
                if carrier in before:
                    prior_rank = 1 + sum(value > before[carrier] for value in before.values())
                    change = f"{prior_rank - rank:+d}" if prior_rank != rank else "0"
                assert shown == [str(rank), change], (carrier, scores[0], section)
                if section == "Claims - Claims Professionals":
                    continue
                column = 4 + 2 * (position if position < 4 else position - 1)
                rounded = Decimal(own.numerator * 10) / Decimal(own.denominator)
                text = str(rounded.quantize(Decimal(1), ROUND_HALF_UP) / 10)
                arrow = "-"
                if carrier in before:
                    yoy = own - before[carrier]
                    arrow = "▲" if yoy > Fraction(1, 5) else "▼" if yoy < -Fraction(1, 5) else "="
                assert scores[column : column + 2] == [f"{float(text):.1f}", arrow]


def test_ranking_colors_follow_the_percentiles_of_the_raw_scores(batch: Path) -> None:
    raw = read_raw(2026).dropna(subset="Score")
    raw["Carrier"] = raw["Carrier"].str.strip().str.title()
    raw = raw[(raw["SurveyCountry"] == "Argentina") & (raw["Carrier"] != "Test Carrier 08")]
    sections = [
        "",
        "Underwriting",
        "Client Focus",
        "Policy Administration",
        "Claims - Claims Professionals",
        "Claims - Non-Claims Professionals",
        "Loss Control",
    ]
    seen = set()
    for number in ("01", "02", "03", "05", "07 A/B"):
        carrier = f"Test Carrier {number}"
        deck = batch / "output" / "Argentina" / f"{file_name(carrier)} - Executive Summary.pptx"
        shapes = list(Presentation(str(deck)).slides)[21 - 28].shapes
        grid = max((s.table for s in shapes if s.has_table), key=lambda g: len(g.columns))
        for row in list(grid.rows)[1:]:
            for position, section in enumerate(sections):
                cell = row.cells[1 + 2 * position]
                if not cell.text:
                    continue
                rows = raw if row.cells[0].text == "All Lines" else (
                    raw[raw["SurveyPractice"] == row.cells[0].text]
                )  # fmt: skip
                rows = rows[rows["Section"] == section] if section else rows
                means = rows.groupby("Carrier")["Score"].mean().to_dict()
                own = means[carrier]
                low, middle, high = quantiles(means.values(), n=4, method="inclusive")
                expected = (
                    "2F7500" if own == max(means.values())
                    else "C53532" if own == min(means.values())
                    else "6ABF30" if own >= high
                    else "DFECD7" if own >= middle
                    else "FFF3DA" if own >= low
                    else "FFBF00"
                )  # fmt: skip
                assert str(cell.fill.fore_color.rgb) == expected, (carrier, section)
                seen.add(expected)
    assert len(seen) >= 5


def test_version_7_template_gives_the_same_report_without_its_comment(
    batch: Path, tmp_path: Path
) -> None:
    config = write_config(tmp_path)
    text = config.read_text(encoding="utf-8")
    config.write_text(text.replace("Summary_V8", "Summary_V7"), encoding="utf-8")
    options = ["--country", "Argentina", "--carrier", "Test Carrier 02"]
    assert main(["--config", str(config), *options]) == 0
    name = "output/Argentina/Test Carrier 02 - Executive Summary.pptx"
    with zipfile.ZipFile(tmp_path / name) as package:
        assert not [part for part in package.namelist() if "omment" in part]
        assert b"commentRel" not in b"".join(
            package.read(part) for part in package.namelist() if part.startswith("ppt/slides/")
        )

    def texts(path: Path, slide: int) -> list[str]:
        shapes = Presentation(str(path)).slides[slide - 1].shapes
        found = []
        for shape in shapes:
            members = shape.shapes if hasattr(shape, "shapes") else [shape]
            found += [m.text_frame.text for m in members if getattr(m, "has_text_frame", False)]
        return found

    for slide in (6, 9, 11, 16):
        assert texts(tmp_path / name, slide) == texts(batch / name, slide)


def summary(folder: Path) -> dict[str, list[dict[str, Any]]]:
    """Each sheet of the only run summary, as one dictionary per row."""
    (path,) = (folder / "output").glob("Run Summary*.xlsx")
    sheets = {}
    for sheet in load_workbook(path):
        headings, *rows = sheet.iter_rows(values_only=True)
        sheets[sheet.title] = [dict(zip(map(str, headings), row, strict=True)) for row in rows]
    return sheets


def test_summary_lists_every_carrier_with_its_reason(batch: Path) -> None:
    carriers = summary(batch)["Carriers"]
    created = [f"{r['File']}".replace("\\", "/") for r in carriers if r["Status"] == "Created"]
    assert sorted(created) == decks(batch)
    skipped = {(r["Country"], r["Carrier"]): r["Reason"] for r in carriers if not r["File"]}
    assert skipped == {
        ("Argentina", "Test Carrier 06"): "4 responses in Argentina; 5 are needed.",
        ("Chile", "Test Carrier 01"): "3 responses in Chile; 5 are needed.",
    }


def test_summary_lists_carriers_without_a_peer_list(batch: Path, tmp_path: Path) -> None:
    def unlisted(folder: Path) -> set[tuple[str, str]]:
        issues = summary(folder)["Issues"]
        return {(i["Country"], i["Carrier"]) for i in issues if "No report" in i["Issue"]}

    raw = read_raw(2026)
    raw["Carrier"] = raw["Carrier"].str.strip().str.title()
    counts = raw.groupby(["SurveyCountry", "Carrier"])["ResponseID"].nunique()
    peers = pd.read_excel(ROOT / "test_data" / "Peer Practice Data.xlsx")
    listed = set(zip(peers["Country"], peers["Carrier"].str.title(), strict=True))
    expected = set(counts[counts >= 5].index) - listed
    assert ("Argentina", "Test Carrier 08") in expected
    assert unlisted(batch) == expected

    options = ["--country", "brazil", "--slides", "1"]
    assert main(["--config", str(write_config(tmp_path)), *options]) == 0
    assert unlisted(tmp_path) == {pair for pair in expected if pair[0] == "Brazil"}


def test_summary_explains_every_blank_in_the_decks(batch: Path) -> None:
    sheets = summary(batch)
    columns = {
        18: ["Overall", "Underwriting", "Client Focus", "Policy Administration",
             "Claims - Non-Claims Professionals", "Loss Control"],
        21: ["Overall", "Underwriting", "Client Focus", "Policy Administration",
             "Claims - Claims Professionals", "Claims - Non-Claims Professionals", "Loss Control"],
    }  # fmt: skip
    for result in sheets["Carriers"]:
        if result["Status"] != "Created":
            continue
        deck = batch / "output" / str(result["File"])
        pair = (result["Country"], result["Carrier"])
        gaps = [g for g in sheets["Not populated"] if (g["Country"], g["Carrier"]) == pair]
        assert len(gaps) == result["Parts not populated"]
        assert all(gap["Why"] for gap in gaps)
        for slide, sections in columns.items():
            first = 4 if slide == 18 else 1
            blank = {
                f"{row[0]}: {section}"
                for row in table(deck, slide)[1:]
                for position, section in enumerate(sections)
                if not row[first + 2 * position]
            }
            cells = [gap for gap in gaps if gap["Part"] == "Table cell"]
            logged = {gap["Item"] for gap in cells if str(slide) in gap["Slides"].split(", ")}
            assert blank == logged, (deck.name, slide)
        hidden = {number for gap in gaps if gap["Part"] == "Section"
                  for number in gap["Slides"].split(", ")} - {"9"}  # fmt: skip
        assert len(Presentation(str(deck)).slides) == 27 - len(hidden)


def test_summary_reports_missing_prior_year_once(batch: Path) -> None:
    gaps = [g for g in summary(batch)["Not populated"] if g["Carrier"] == "Test Carrier 03"]
    prior = [g["Item"] for g in gaps if g["Part"] == "YoY and rank change"]
    assert prior == ["All rows"]


def test_missing_prior_year_and_hidden_sections(batch: Path) -> None:
    no_prior = table(batch / "output" / ARGENTINA_01.replace("01", "03"), 18)
    assert {row[3] for row in no_prior[1:]} == {"-"}
    smallest = Presentation(str(batch / "output" / ARGENTINA_01.replace("01", "05")))
    titles = [s.shapes.title.text_frame.text for s in smallest.slides if s.shapes.title]
    assert "Claims Professional" not in titles
    assert "Loss Control" not in titles


def test_country_carrier_and_slides_together(tmp_path: Path) -> None:
    config = str(write_config(tmp_path))
    options = ["--country", "brazil", "--carrier", "test carrier 01", "--slides", "7,9-11"]
    assert main(["--config", config, *options]) == 0
    assert decks(tmp_path) == ["Brazil/Test Carrier 01 - Executive Summary (slides 7, 9, 11).pptx"]
    deck = Presentation(str(tmp_path / "output" / decks(tmp_path)[0]))
    titles = [slide.shapes.title.text_frame.text for slide in deck.slides]
    assert titles == ["Demographics", "Overall Survey Results", "Underwriting"]


def test_carrier_alone_covers_every_country(tmp_path: Path) -> None:
    options = ["--carrier", "Test Carrier 07 A/B", "--slides", "1"]
    assert main(["--config", str(write_config(tmp_path)), *options]) == 0
    assert [name.split("/")[0] for name in decks(tmp_path)] == ["Argentina", "Brazil"]


def test_chosen_slide_with_too_few_responses_creates_nothing(tmp_path: Path) -> None:
    options = ["--country", "Argentina", "--carrier", "Test Carrier 05", "--slides", "14"]
    assert main(["--config", str(write_config(tmp_path)), *options]) == 0
    assert decks(tmp_path) == []


@pytest.mark.parametrize(
    "options",
    [["--carrier", "Nobody"], ["--country", "Peru"], ["--country", "Chile", "--carrier",
      "Test Carrier 02"]],
)  # fmt: skip
def test_unknown_names_stop_the_run(tmp_path: Path, options: list[str]) -> None:
    assert main(["--config", str(write_config(tmp_path)), *options]) == 2


def test_open_deck_is_reported_and_the_rest_continue(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def locked(report: Any, config: Any, destination: Path, slides: Any) -> None:
        if "Argentina" in str(destination):
            raise PermissionError(13, "locked", str(destination))
        write_deck(report, config, destination, slides)

    monkeypatch.setattr("survey_report.__main__.write_deck", locked)
    options = ["--carrier", "Test Carrier 01", "--slides", "1"]
    assert main(["--config", str(write_config(tmp_path)), *options]) == 1
    assert [name.split("/")[0] for name in decks(tmp_path)] == ["Brazil"]
    sheets = summary(tmp_path)
    statuses = {r["Country"]: r["Status"] for r in sheets["Carriers"]}
    assert statuses == {"Argentina": "Failed", "Brazil": "Created", "Chile": "Skipped"}
    errors = [r for r in sheets["Issues"] if r["Severity"] == "Error"]
    assert [(r["Country"], "open in another program" in r["Issue"]) for r in errors] == [
        ("Argentina", True)
    ]


def test_slide_list_rules() -> None:
    assert parse_slides("9, 11-13") == [9, 11, 12, 13]
    assert parse_slides("9-11") == [9, 11]
    for text in ("10", "2", "nine", "", "30"):
        with pytest.raises(Exception, match="slide"):
            parse_slides(text)


def test_file_names_are_valid_and_never_shared() -> None:
    assert file_name('A/B: "C"? Ltd.') == "A_B_ _C__ Ltd"
    with pytest.raises(DataError, match="same file name"):
        destinations([("Peru", "A/B"), ("Peru", "A:B")], Path("out"), None)


def test_unexpected_error_in_one_carrier_is_logged_and_the_rest_continue(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def broken(data: Any, country: str, carrier: str, sections: Any) -> Any:
        if country == "Argentina":
            raise ValueError("odd value")
        return build_report(data, country, carrier, sections)

    monkeypatch.setattr("survey_report.__main__.build_report", broken)
    options = ["--carrier", "Test Carrier 02", "--slides", "1"]
    assert main(["--config", str(write_config(tmp_path)), *options]) == 1
    assert [name.split("/")[0] for name in decks(tmp_path)] == ["Brazil"]
    (error,) = [r for r in summary(tmp_path)["Issues"] if r["Severity"] == "Error"]
    assert (error["Carrier"], error["Issue"]) == ("Test Carrier 02", "ValueError: odd value")
