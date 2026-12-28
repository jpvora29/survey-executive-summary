"""All report calculations. Values stay unrounded here; rounding happens on display."""

from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Decimal

import pandas as pd

from survey_report.data import NOT_SPECIFIED, SurveyData, count_responses

MIN_RESPONSES = 5
MAX_CATEGORIES = 10
MAX_OFFICES = 5
OTHERS = "Others"
OTHERS_NAMES = frozenset({"other", "others"})  # The survey can have a category of its own
ALL_LINES = "All Lines"
CLAIMS_PRACTICE = "claims"
OVERALL = "Overall"


@dataclass(frozen=True)
class PeerScore:
    carrier: float
    peer_avg: float
    peer_high: float
    peer_low: float
    responses: int

    @property
    def variance(self) -> float:
        return difference(self.carrier, self.peer_avg)


@dataclass(frozen=True)
class CategoryCount:
    name: str
    carrier: int
    peer_avg: float


@dataclass(frozen=True)
class KpiCard:
    name: str
    responses: int
    share: float  # The carrier's part of all responses in the category in the country
    peer_share: float  # The same for the average peer


@dataclass(frozen=True)
class ScoreSlide:
    slide: int
    overall: PeerScore
    items: Mapping[str, PeerScore]


@dataclass(frozen=True)
class Cell:
    """One practice and section. `yoy` and `change` are None without prior-year data."""

    score: PeerScore
    yoy: float | None
    rank: int
    last_rank: int
    quartile: int  # 1 is the top quarter of the peer set
    change: int | None


@dataclass(frozen=True)
class PracticeRow:
    name: str
    total_responses: int
    responses: int
    yoy_responses: int | None
    cells: Mapping[str, Cell]  # Section name, or OVERALL. A hidden cell is left out.


@dataclass(frozen=True)
class Report:
    country: str
    carrier: str
    responses: int
    country_participants: int  # Everyone who responded in the country, for any carrier
    country_share: float
    cards: tuple[KpiCard, ...]
    counts: Mapping[str, tuple[CategoryCount, ...]]  # Survey column -> chart categories
    score_slides: Mapping[int, ScoreSlide]
    practices: tuple[PracticeRow, ...]


def xl_round(value: float, digits: int = 0) -> float:
    """Round half away from zero, as Excel does."""
    step = Decimal(1).scaleb(-digits)
    return float(Decimal(str(value)).quantize(step, rounding=ROUND_HALF_UP))


def difference(first: float, second: float) -> float:
    """Subtract without binary noise, so that 7.2 - 7.0 is exactly 0.2 at a band limit."""
    return xl_round(first - second, 9)


def score(rows: pd.DataFrame, carrier: str) -> PeerScore | None:
    """Carrier score against its peers. `rows` holds the peer set only, for one cut."""
    scored = rows[rows["Score"].notna()]
    own = scored[scored["Carrier"] == carrier]
    if own.empty:
        return None
    by_carrier = scored.groupby("Carrier")["Score"].mean()
    return PeerScore(
        carrier=float(own["Score"].mean()),
        peer_avg=float(scored["Score"].mean()),  # Pooled: total of scores / number of scores
        peer_high=float(by_carrier.max()),
        peer_low=float(by_carrier.min()),
        responses=count_responses(own),
    )


def _visible_score(rows: pd.DataFrame, carrier: str) -> PeerScore | None:
    result = score(rows, carrier)
    return result if result and result.responses >= MIN_RESPONSES else None


def _responses(rows: pd.DataFrame, column: str, carrier: str) -> dict[str, tuple[int, float]]:
    """Per category: carrier responses, and the average over peers with a response in it.

    Responses are unique per carrier. The carrier is one of its own peers. Categories come
    by carrier count, highest first, then alphabetical.
    """
    counts = rows.groupby([column, "Carrier"])["ResponseID"].nunique().unstack(fill_value=0)
    own = {str(name): int(count) for name, count in counts[carrier].items()}
    averages = counts.sum(axis=1) / counts.gt(0).sum(axis=1)
    average = {str(name): float(value) for name, value in averages.items()}
    return {
        name: (own[name], average[name])
        for name in sorted(own, key=lambda n: (-own[n], n.casefold()))
    }


def category_counts(rows: pd.DataFrame, column: str, carrier: str) -> tuple[CategoryCount, ...]:
    """Ten named categories, then Others, which is left out if the carrier has none in it."""
    counts = _responses(rows, column, carrier)
    if len(counts) > MAX_CATEGORIES:
        named = [name for name in counts if name.casefold() not in OTHERS_NAMES]
        kept = named[:MAX_CATEGORIES]
        grouped = rows[column].where(rows[column].isin(kept), OTHERS)
        counts = _responses(rows.assign(**{column: grouped}), column, carrier)
        counts[OTHERS] = counts.pop(OTHERS)  # Always last, whatever its size
    return tuple(
        CategoryCount(name, own, average)
        for name, (own, average) in counts.items()
        if own or name.casefold() not in OTHERS_NAMES
    )


def without_blanks(names: Iterable[str]) -> list[str]:
    """Leave out grouped and blank categories, unless there is nothing else to name."""
    names = list(names)
    return [name for name in names if name not in (NOT_SPECIFIED, OTHERS)] or names


def _top_card(market: pd.DataFrame, rows: pd.DataFrame, column: str, carrier: str) -> KpiCard:
    """`market` holds every carrier in the country and `rows` only the peer set."""
    counts = _responses(rows, column, carrier)
    name = without_blanks(counts)[0]
    own, average = counts[name]
    total = count_responses(market[market[column] == name])
    return KpiCard(
        name=name,
        responses=own,
        share=100 * own / total,
        peer_share=100 * average / total,
    )


def _score_slides(
    rows: pd.DataFrame, carrier: str, sections: Mapping[int, str]
) -> dict[int, ScoreSlide]:
    by_section = {slide: rows[rows["Section"] == name] for slide, name in sections.items()}
    scopes: dict[int, tuple[pd.DataFrame, dict[str, pd.DataFrame]]] = {
        9: (rows, {sections[slide]: by_section[slide] for slide in sorted(sections)})
    }
    for slide, section_rows in by_section.items():
        groups = {str(name): part for name, part in section_rows.groupby("Attribute")}
        attributes = {name: groups[name] for name in sorted(groups, key=str.casefold)}
        scopes[slide] = (section_rows, attributes)

    slides = {}
    for slide, (scope_rows, parts) in scopes.items():
        overall = _visible_score(scope_rows, carrier)
        items = {
            name: result
            for name, part in parts.items()
            if (result := _visible_score(part, carrier)) is not None
        }
        if overall and items:
            slides[slide] = ScoreSlide(slide, overall, items)
    return slides


def _averages(rows: pd.DataFrame) -> dict[str, float]:
    """Average score of each carrier that has one."""
    means = rows[rows["Score"].notna()].groupby("Carrier")["Score"].mean()
    return {str(name): xl_round(float(mean), 9) for name, mean in means.items()}


def _rank(averages: Mapping[str, float], carrier: str) -> int:
    """The highest average is rank 1. Ties share the better rank."""
    return 1 + sum(average > averages[carrier] for average in averages.values())


def _quartile(averages: Mapping[str, float], carrier: str) -> int:
    """1 to 4, from the 75th, 50th and 25th percentiles, as in Excel's QUARTILE.INC."""
    scores = pd.Series(list(averages.values()))
    cutoffs = [xl_round(float(scores.quantile(share)), 9) for share in (0.75, 0.5, 0.25)]
    return 1 + sum(averages[carrier] < cutoff for cutoff in cutoffs)


def _cell(current: pd.DataFrame, prior: pd.DataFrame, carrier: str) -> Cell | None:
    now = _visible_score(current, carrier)
    if now is None:
        return None
    before = score(prior, carrier)
    averages = _averages(current)
    rank = _rank(averages, carrier)
    return Cell(
        score=now,
        yoy=difference(now.carrier, before.carrier) if before else None,
        rank=rank,
        last_rank=max(_rank(averages, name) for name in averages),
        quartile=_quartile(averages, carrier),
        change=_rank(_averages(prior), carrier) - rank if before else None,
    )


def _practice_row(
    name: str,
    market: pd.DataFrame,
    current: pd.DataFrame,
    prior: pd.DataFrame,
    carrier: str,
    sections: Mapping[int, str],
) -> PracticeRow | None:
    responses = count_responses(current[current["Carrier"] == carrier])
    if responses < MIN_RESPONSES:
        return None
    before = count_responses(prior[prior["Carrier"] == carrier])
    cells = {OVERALL: _cell(current, prior, carrier)}
    for section in sections.values():
        cells[section] = _cell(
            current[current["Section"] == section], prior[prior["Section"] == section], carrier
        )
    return PracticeRow(
        name=name,
        total_responses=count_responses(market),
        responses=responses,
        yoy_responses=responses - before if before else None,
        cells={section: cell for section, cell in cells.items() if cell},
    )


def response_counts(data: SurveyData, country: str, carrier: str) -> tuple[int, int]:
    """Unique responses for the carrier, and everyone who took part in the country."""
    market = data.current[data.current["SurveyCountry"] == country]
    return count_responses(market[market["Carrier"] == carrier]), count_responses(market)


def build_report(
    data: SurveyData, country: str, carrier: str, sections: Mapping[int, str]
) -> Report | None:
    """Return None when the carrier has too few responses in the country for a report."""
    peers = data.peer_sets[(country, carrier)]
    market = data.current[data.current["SurveyCountry"] == country]
    responses, participants = response_counts(data, country, carrier)
    if responses < MIN_RESPONSES:
        return None

    current = market[market["Carrier"].isin(peers)]
    in_country = data.prior["SurveyCountry"] == country
    prior = data.prior[in_country & data.prior["Carrier"].isin(peers)]

    own_cities = set(current.loc[current["Carrier"] == carrier, "Level5Descr"]) - {NOT_SPECIFIED}
    last_card = "Level5Descr" if len(own_cities) > 1 else "SurveyRole"
    chart_columns = ("SurveyPractice", "SurveyRole", "SurveySegment", "Level5Descr")
    counts = {column: category_counts(current, column, carrier) for column in chart_columns}
    counts["Level5Descr"] = counts["Level5Descr"][:MAX_OFFICES]  # The rest are not grouped

    rows = []
    for practice in sorted(set(current["SurveyPractice"]), key=str.casefold):
        if practice.casefold() == CLAIMS_PRACTICE:
            continue
        everyone, now, before = (
            frame[frame["SurveyPractice"] == practice] for frame in (market, current, prior)
        )
        rows.append(_practice_row(practice, everyone, now, before, carrier, sections))
    rows.append(_practice_row(ALL_LINES, market, current, prior, carrier, sections))

    return Report(
        country=country,
        carrier=carrier,
        responses=responses,
        country_participants=participants,
        country_share=100 * responses / participants,
        cards=tuple(
            _top_card(market, current, column, carrier)
            for column in ("SurveyPractice", "SurveySegment", last_card)
        ),
        counts=counts,
        score_slides=_score_slides(current, carrier, sections),
        practices=tuple(row for row in rows if row),
    )
