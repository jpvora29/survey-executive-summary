"""Fills the PowerPoint template for one report. No calculations beyond display rounding."""

from collections.abc import Collection, Iterator, Mapping, Sequence
from copy import deepcopy
from math import floor
from operator import attrgetter
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from survey_report.commentary import NOTABLE, composition, observations, variance_band
from survey_report.data import Config
from survey_report.metrics import (
    OVERALL,
    CategoryCount,
    Cell,
    PracticeRow,
    Report,
    ScoreSlide,
    xl_round,
)

# python-pptx has no type information, so its objects are typed as Any.
Slide = Any
Shape = Any

DYNAMIC_SLIDES = (1, 4, 6, 7, 9, 11, 12, 13, 14, 15, 16, 18, 20, 21)
FOOTER = "peer carrier average vs. "  # Slide 6. A sample carrier name follows it
DIVIDERS = {8: (9,), 10: (11, 12, 13, 14, 15, 16)}
CLAIMS_PROFESSIONALS_SLIDE = 14
MAX_TEXT_RIGHT = Inches(12.83)  # Right margin of the template
TABLE_ROWS = 18  # Practices plus All Lines that fit on slides 18, 20 and 21

# Colors match the legends printed in the template. Names such as accent2 are theme colors.
VARIANCE_COLORS = {
    3: "2F7500",
    2: "6ABF30",
    1: "B0DC92",
    0: "B9B6B1",
    -1: "FFD98A",
    -2: "FFBF00",
    -3: "C00000",
}
TABLE_VARIANCE_COLORS = {**VARIANCE_COLORS, 0: "F7F3EE", -3: "C53532"}
SCORE_COLORS = (  # Lowest displayed score in the band, color
    (7.6, "8F20DE"),
    (7.1, "DEB1FF"),
    (6.6, "F5E8FF"),
    (6.1, "F7F3EE"),
    (5.6, "accent4"),
    (5.1, "accent3"),
    (0.0, "accent2"),
)
BEST, WORST = "2F7500", "C53532"
QUARTILE_COLORS = ("6ABF30", "DFECD7", "FFF3DA", "FFBF00")
DARK_FILLS = {"8F20DE", "accent2", "2F7500", "C53532", "C00000"}  # These need white text
GREEN, RED, NEUTRAL = "2F7500", "C00000", "1A1A2E"
ARROWS = {"▲": "2E7D32", "▼": "C62828", "=": "607D8B", "-": NEUTRAL}


LABEL_PARTS = (  # In the order the file format requires
    "numFmt",
    "spPr",
    "txPr",
    "dLblPos",
    "showLegendKey",
    "showVal",
    "showCatName",
    "showSerName",
    "showPercent",
    "showBubbleSize",
)


class TemplateError(Exception):
    """The template does not have the shape this code expects."""


def _shapes(shapes: Any) -> Iterator[Shape]:
    for shape in shapes:
        if hasattr(shape, "shapes"):
            yield from _shapes(shape.shapes)
        else:
            yield shape


def _find_text(slide: Slide, text: str) -> Shape:
    for shape in _shapes(slide.shapes):
        if shape.has_text_frame and text in shape.text_frame.text:
            return shape
    raise TemplateError(f"The template has no text box containing '{text}'.")


def _set_runs(paragraph: Any, texts: Sequence[str]) -> None:
    """Replace the text of each run, keeping its format. Extra runs are removed."""
    for run, text in zip(paragraph.runs, texts, strict=False):
        run.text = text
    for run in paragraph.runs[len(texts) :]:
        run._r.getparent().remove(run._r)


def _set_bold_parts(paragraph: Any, parts: Sequence[tuple[str, bool]]) -> None:
    first = paragraph.runs[0]._r
    for text, bold in parts:
        copy = deepcopy(first)
        first.addprevious(copy)
        copy.text = text
        copy.get_or_add_rPr().set("b", "1" if bold else "0")
    for run in paragraph.runs[len(parts) :]:
        run._r.getparent().remove(run._r)


def _fit(runs: Sequence[Any], width: int, largest: float, smallest: float = 12) -> None:
    """Give one-line headings the same size, small enough for the longest to fit."""
    longest = max(len(run.text) for run in runs)
    size = width / Pt(1) / (0.6 * max(longest, 1))  # 0.6 em is a safe width for bold Arial
    for run in runs:
        run.font.size = Pt(floor(min(largest, max(smallest, size))))
        run._r.rPr.attrib.pop("spc", None)  # One template heading has squeezed letters


def _color(color: str) -> Any:
    kind = "schemeClr" if color.startswith("accent") else "srgbClr"
    fill = etree.Element(qn("a:solidFill"))
    etree.SubElement(fill, qn(f"a:{kind}")).set("val", color)
    return fill


def _charts(slide: Slide) -> list[Any]:
    return [shape.chart for shape in _shapes(slide.shapes) if getattr(shape, "has_chart", False)]


def _chart(slide: Slide, kind: XL_CHART_TYPE) -> Any:
    return next(chart for chart in _charts(slide) if chart.chart_type == kind)


def _fill_chart(
    chart: Any, categories: Sequence[str], series: Mapping[str, Sequence[float]], digits: int
) -> None:
    """Write values as displayed: the chart's data sheet is visible to the carrier."""
    data = CategoryChartData(number_format="0.0" if digits else "0")
    data.categories = categories
    for name, values in series.items():
        data.add_series(name, [xl_round(value, digits) for value in values])
    chart.replace_data(data)


def _fill_count_chart(chart: Any, counts: Sequence[CategoryCount], names: tuple[str, str]) -> None:
    # Two template charts run right to left, so their data goes in reverse.
    reverse = chart._chartSpace.xpath("//c:catAx/c:scaling/c:orientation[@val='maxMin']")
    items = list(reversed(counts)) if reverse else list(counts)
    series: dict[str, list[float]] = {
        names[0]: [i.carrier for i in items],
        names[1]: [i.peer_avg for i in items],
    }
    _fill_chart(chart, [item.name for item in items], series, digits=0)


def _recolor_labels(series: Any, indexes: Collection[int], color: str) -> None:
    """Give the value labels of some points their own font color."""
    labels = series._element.find(qn("c:dLbls"))
    shared = [labels.find(qn(f"c:{name}")) for name in LABEL_PARTS]
    for index in sorted(indexes, reverse=True):
        label = etree.Element(qn("c:dLbl"))
        etree.SubElement(label, qn("c:idx")).set("val", str(index))
        label.extend([deepcopy(part) for part in shared if part is not None])
        fill = next(label.find(qn("c:txPr")).iter(qn("a:solidFill")))
        fill.getparent().replace(fill, _color(color))
        labels.insert(0, label)


def _show_labels_above_bars(chart: Any) -> None:
    """The role chart has white peer labels, made for dark bars. Recolor those off the bar."""
    bars, line = chart.plots[0].series[0].values, chart.plots[1].series[0]
    label_height = 0.05 * max(*bars, *line.values)
    above = [i for i, bar in enumerate(bars) if line.values[i] - label_height > bar]
    _recolor_labels(line, above, "accent2")


def _widen_legend(chart: Any, chart_width: int, name: str) -> None:
    """Fit the carrier name, keeping the right edge. A cut name also hides the next entry."""
    layout = chart._chartSpace.xpath("//c:legend/c:layout/c:manualLayout")[0]
    left, width = layout.find(qn("c:x")), layout.find(qn("c:w"))
    right = float(left.get("val")) + float(width.get("val"))
    needed = (len(name) * 0.6 * 12 + 36) * Pt(1) / chart_width
    new_width = min(right, max(float(width.get("val")), needed))
    left.set("val", str(right - new_width))
    width.set("val", str(new_width))


def _color_bars(chart: Any, colors: Sequence[str]) -> None:
    series = chart.plots[0].series[0]._element
    for point in series.findall(qn("c:dPt")):
        series.remove(point)
    anchor = series.find(qn("c:invertIfNegative"))
    for index, color in reversed(list(enumerate(colors))):
        point = etree.Element(qn("c:dPt"))
        etree.SubElement(point, qn("c:idx")).set("val", str(index))
        etree.SubElement(point, qn("c:invertIfNegative")).set("val", "0")
        etree.SubElement(point, qn("c:bubble3D")).set("val", "0")
        look = deepcopy(series.find(qn("c:spPr")))
        look.replace(look.find(qn("a:solidFill")), _color(color))
        point.append(look)
        anchor.addnext(point)


def _fill_cover(slide: Slide, report: Report, config: Config) -> None:
    name = _find_text(slide, "*Carrier Name*").text_frame.paragraphs[0]
    _set_runs(name, [report.carrier])
    _set_runs(_find_text(slide, "Q2, 2027").text_frame.paragraphs[0], [config.cover_date])


def _fill_overview(slide: Slide, config: Config) -> None:
    table = next(shape for shape in slide.shapes if shape.has_table).table
    values = ((config.participants, config.response_rate), (config.duration, config.gwp))
    for row, texts in enumerate(values):
        for column, text in enumerate(texts):
            table.cell(row, column).text_frame.paragraphs[0].runs[0].text = text


def _fill_demographics(slide: Slide, report: Report) -> None:
    pill_width = min(s.width for s in _shapes(slide.shapes) if s.name.startswith("Rectangle: R"))
    pills = sorted(
        (
            shape
            for shape in _shapes(slide.shapes)
            if shape.has_text_frame and "XX.X" in shape.text_frame.text and shape.height < Pt(30)
        ),
        key=attrgetter("left"),
    )
    # Find every text before changing any, because a carrier name could match a later search.
    boxes = [_find_text(slide, text) for text in ("*Carrier Name*", "CE/CM", "RM", "New York")]
    footer = _find_text(slide, FOOTER).text_frame.paragraphs[0]
    if len(pills) != len(boxes):
        raise TemplateError(
            f"Slide 6 should have four cards, each with a box showing 'XX.X%'. Found {len(pills)}."
        )

    heading, count, note = boxes[0].text_frame.paragraphs
    _set_runs(heading, [report.carrier])
    headings = [heading.runs[0]]
    _set_runs(count, [f"{report.responses} Responses"])
    _set_runs(note, [f"{report.country_participants:,} Total Survey Participants"])
    _set_runs(pills[0].text_frame.paragraphs[0], [f"{xl_round(report.country_share, 1):.1f}%"])

    for card, box, pill in zip(report.cards, boxes[1:], pills[1:], strict=True):
        paragraphs = box.text_frame.paragraphs
        responses = f"{card.responses} Responses"
        if len(paragraphs) == 3:
            _set_runs(paragraphs[0], [card.name])
            _set_runs(paragraphs[1], [responses])
        else:  # The city card holds its name and count in one paragraph with a line break
            _set_runs(paragraphs[0], [card.name, responses])
        headings.append(paragraphs[0].runs[0])
        _set_runs(paragraphs[-1], [f"Footprint {xl_round(card.share, 1):.1f}%"])
        average = f"Peer Average: {xl_round(card.peer_share, 1):.1f}%"
        _set_runs(pill.text_frame.paragraphs[0], [average])

    _fit(headings, pill_width, largest=26)

    _set_runs(footer, [footer.text.partition(FOOTER)[0] + FOOTER + report.carrier])
    frame = next(shape for shape in _shapes(slide.shapes) if getattr(shape, "has_chart", False))
    chart = frame.chart
    _widen_legend(chart, frame.width, report.carrier)
    _fill_count_chart(chart, report.counts["SurveyPractice"], (report.carrier, "Peers"))
    # Wrap long practice names. PowerPoint would otherwise slant them and cut them off.
    chart._chartSpace.xpath("//c:catAx/c:txPr/a:bodyPr")[0].set("rot", "0")
    chart.category_axis.tick_labels.font.size = Pt(9)


def _fill_composition(slide: Slide, report: Report) -> None:
    charts = {chart.plots[0].series[0].name: chart for chart in _charts(slide)}
    for column, name, title in (
        ("SurveyRole", "Role", "Response by Survey Role"),
        ("SurveySegment", "Segment", "Response by Client Segment"),
        ("Level5Descr", "Office", "Response by Office"),
    ):
        counts = report.counts[column]
        _fill_count_chart(charts[name], counts, (name, "Peer Avg."))
        if name == "Role":
            _show_labels_above_bars(charts[name])
        box = _find_text(slide, title)
        box.width = min(box.width, MAX_TEXT_RIGHT - box.left)
        paragraphs = box.text_frame.paragraphs
        _set_bold_parts(paragraphs[1], composition(counts, report.carrier, report.responses))
        for stray in paragraphs[2:]:
            stray._p.getparent().remove(stray._p)


def _fill_scores(slide: Slide, content: ScoreSlide, carrier: str) -> None:
    title = slide.shapes.title.text_frame.text
    overall, items = content.overall, content.items
    names, scores = list(items), list(items.values())

    box = _score_box(slide)
    _set_runs(box.text_frame.paragraphs[0], [f"{xl_round(overall.carrier, 1):.1f}"])
    scope = "overall performance" if content.slide == 9 else title
    if content.slide != 9:
        heading = _find_text(slide, " vs. Peer Score").text_frame.paragraphs[0]
        _set_runs(heading, [f"{carrier} vs. Peer Score"])
    text = _find_text(slide, "Performance is above peer average").text_frame.paragraphs[0]
    _set_runs(text, [observations(content, carrier, scope)])

    _fill_chart(
        _chart(slide, XL_CHART_TYPE.BAR_CLUSTERED),
        [carrier, "Peer High", "Peer Avg", "Peer Low"],
        {"Score": [overall.carrier, overall.peer_high, overall.peer_avg, overall.peer_low]},
        digits=1,
    )
    columns = _chart(slide, XL_CHART_TYPE.COLUMN_CLUSTERED)
    _fill_chart(columns, names, {"Section Score": [item.carrier for item in scores]}, digits=1)
    colors = [VARIANCE_COLORS[variance_band(item.variance)] for item in scores]
    _color_bars(columns, colors)
    if content.slide != 9:  # Labels sit inside the bars on the section slides
        dark = [index for index, color in enumerate(colors) if color in DARK_FILLS]
        _recolor_labels(columns.plots[0].series[0], dark, "FFFFFF")

    lines = _chart(slide, XL_CHART_TYPE.LINE_MARKERS)
    series = {
        carrier: [item.carrier for item in scores],
        "Peer High": [item.peer_high for item in scores],
        "Peer Avg": [item.peer_avg for item in scores],
        "Peer Low": [item.peer_low for item in scores],
    }
    _fill_chart(lines, names, series, digits=1)
    # Half a point below the lowest value, so that its marker and label stay visible.
    lowest = min(item.peer_low for item in scores)
    lines.value_axis.minimum_scale = max(0, floor((lowest - 0.2) * 2) / 2)


def _score_box(slide: Slide) -> Shape:
    for shape in _shapes(slide.shapes):
        if shape.has_text_frame and [p.text for p in shape.text_frame.paragraphs][1:] == [
            "Overall Score"
        ]:
            return shape
    raise TemplateError("A score slide has no 'Overall Score' box.")


def _score_color(value: float) -> str:
    shown = xl_round(value, 1)
    return next(color for lowest, color in SCORE_COLORS if shown >= lowest)


def _rank_color(cell: Cell) -> str:
    if cell.rank == 1:
        return BEST
    if cell.rank == cell.last_rank:
        return WORST
    return QUARTILE_COLORS[cell.quartile - 1]


def _arrow(yoy: float | None) -> str:
    if yoy is None:
        return "-"
    return "▲" if yoy > NOTABLE else "▼" if yoy < -NOTABLE else "="


def _signed(value: int | None) -> tuple[str, str]:
    """Text and font color of a change in count or rank."""
    if value is None:
        return "-", NEUTRAL
    return (f"{value:+d}", GREEN if value > 0 else RED) if value else ("0", NEUTRAL)


def _write_cell(cell: Any, text: str, fill: str | None = None, font: str | None = None) -> None:
    run = cell.text_frame.paragraphs[0].runs[0]
    run.text = text
    if fill in DARK_FILLS:
        font = "FFFFFF"
    if font:
        properties = run._r.get_or_add_rPr()
        properties.replace(properties.find(qn("a:solidFill")), _color(font))
    cell.fill.background()
    if fill:
        blank = cell._tc.tcPr.find(qn("a:noFill"))
        cell._tc.tcPr.replace(blank, _color(fill))


def _row_count(table: Any) -> int:
    return len(table.rows)


def _practice_table(slide: Slide, count: int) -> Any:
    """Resize the table to `count` rows below the header, the last one being All Lines."""
    table = max((shape.table for shape in slide.shapes if shape.has_table), key=_row_count)
    body = [row._tr for row in list(table.rows)[1:]]
    # Copy a row with text in every cell, because a blank cell has no format to reuse.
    pattern = next(
        row._tr for row in list(table.rows)[1:-1] if all(cell.text.strip() for cell in row.cells)
    )
    last = body[-1]
    for number in range(count - 1):
        copy = deepcopy(pattern)
        for row_id in copy.iter("{http://schemas.microsoft.com/office/drawing/2014/main}rowId"):
            row_id.set("val", str(20000 + number))
        last.addprevious(copy)
    for row in body[:-1]:
        row.getparent().remove(row)
    if count > TABLE_ROWS:
        for row in list(table.rows)[1:]:
            row.height = row.height * TABLE_ROWS // count
    return table


def _fill_practice_scores(
    slide: Slide, report: Report, sections: Sequence[str], by_variance: bool
) -> None:
    table = _practice_table(slide, len(report.practices))
    _set_runs(table.cell(0, 2).text_frame.paragraphs[0], [report.carrier])
    for index, row in enumerate(report.practices, start=1):
        cells = table.rows[index].cells
        change, font = _signed(row.yoy_responses)
        _write_cell(cells[0], row.name)
        _write_cell(cells[1], str(row.total_responses))
        _write_cell(cells[2], str(row.responses))
        _write_cell(cells[3], change, font=font)
        for position, section in enumerate(sections):
            score_cell, yoy_cell = cells[4 + 2 * position], cells[5 + 2 * position]
            content = row.cells.get(section)
            if content is None:
                _write_cell(score_cell, "")
                _write_cell(yoy_cell, "")
                continue
            value, arrow = content.score.carrier, _arrow(content.yoy)
            band = variance_band(content.score.variance)
            fill = TABLE_VARIANCE_COLORS[band] if by_variance else _score_color(value)
            _write_cell(score_cell, f"{xl_round(value, 1):.1f}", fill=fill)
            _write_cell(yoy_cell, arrow, font=ARROWS[arrow])


def _fill_ranking(slide: Slide, rows: Sequence[PracticeRow], sections: Sequence[str]) -> None:
    table = _practice_table(slide, len(rows))
    for index, row in enumerate(rows, start=1):
        cells = table.rows[index].cells
        _write_cell(cells[0], row.name)
        for position, section in enumerate(sections):
            rank_cell, change_cell = cells[1 + 2 * position], cells[2 + 2 * position]
            content = row.cells.get(section)
            if content is None:
                _write_cell(rank_cell, "")
                _write_cell(change_cell, "")
                continue
            change, font = _signed(content.change)
            _write_cell(rank_cell, str(content.rank), fill=_rank_color(content))
            _write_cell(change_cell, change, font=font)


def _keep_slides(presentation: Any, keep: Collection[int]) -> None:
    ids = presentation.slides._sldIdLst
    for number, entry in reversed(list(enumerate(list(ids), start=1))):
        if number not in keep:
            presentation.part.drop_rel(entry.rId)
            ids.remove(entry)


def _remove_personal_details(presentation: Any) -> None:
    """Clear the author, comments, commenters and the preview of the unfilled template."""
    presentation.core_properties.author = ""
    presentation.core_properties.last_modified_by = ""
    part = presentation.part
    for rel_id in [
        key for key, rel in part.rels.items() if rel.reltype.lower().endswith("authors")
    ]:
        part.rels.pop(rel_id)
    for slide in presentation.slides:
        rels = slide.part.rels
        for rel_id in [key for key, rel in rels.items() if rel.reltype.endswith("/comments")]:
            rels.pop(rel_id)
            for link in slide._element.xpath(f'//*[local-name()="commentRel"][@r:id="{rel_id}"]'):
                extension = link.getparent()
                extension.getparent().remove(extension)
    package = part.package._rels
    for rel_id in [key for key, rel in package.items() if rel.reltype.endswith("/thumbnail")]:
        package.pop(rel_id)


def visible_slides(report: Report, requested: Collection[int] | None) -> list[int]:
    """Template slide numbers that go in the deck. `requested` limits it to those slides."""
    hidden = {9, *range(11, 17)} - set(report.score_slides)
    shown = [number for number in range(1, 28) if number not in hidden]
    if requested is not None:
        return [number for number in shown if number in requested]
    return [n for n in shown if n not in DIVIDERS or not hidden.issuperset(DIVIDERS[n])]


def write_deck(report: Report, config: Config, destination: Path, slides: Sequence[int]) -> None:
    presentation = Presentation(str(config.template))
    pages = dict(enumerate(presentation.slides, start=1))
    if len(pages) != 27:
        raise TemplateError(f"The template has {len(pages)} slides instead of 27.")

    all_sections = [config.sections[slide] for slide in sorted(config.sections)]
    without_claims = [s for s in all_sections if s != config.sections[CLAIMS_PROFESSIONALS_SLIDE]]
    for number in slides:
        page = pages[number]
        if number == 1:
            _fill_cover(page, report, config)
        elif number == 4:
            _fill_overview(page, config)
        elif number == 6:
            _fill_demographics(page, report)
        elif number == 7:
            _fill_composition(page, report)
        elif number in report.score_slides:
            _fill_scores(page, report.score_slides[number], report.carrier)
        elif number in (18, 20):
            _fill_practice_scores(
                page, report, [OVERALL, *without_claims], by_variance=number == 20
            )
        elif number == 21:
            _fill_ranking(page, report.practices, [OVERALL, *all_sections])

    _keep_slides(presentation, slides)
    _remove_personal_details(presentation)
    destination.parent.mkdir(parents=True, exist_ok=True)
    presentation.save(str(destination))
