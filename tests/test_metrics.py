"""Hand-worked cases. Each expected value can be checked on paper from the rows above it."""

from collections.abc import Iterable, Sequence

import pandas as pd
import pytest

from survey_report.commentary import composition, observations, variance_band
from survey_report.data import SurveyData
from survey_report.metrics import (
    ALL_LINES,
    OVERALL,
    CategoryCount,
    PeerScore,
    Report,
    ScoreSlide,
    build_report,
    category_counts,
    difference,
    score,
    xl_round,
)

SECTIONS = {11: "Underwriting", 14: "Claims"}


def survey(
    responses: Iterable[tuple[str, Sequence[float | None]]], prefix: str = "R", **fixed: str
) -> pd.DataFrame:
    """One tuple per response: the carrier and its scores."""
    base = {
        "SurveyCountry": "Peru",
        "SurveyPractice": "Marine",
        "SurveySegment": "Risk",
        "SurveyRole": "Client",
        "Level5Descr": "Lima",
        "Section": "Underwriting",
        "Attribute": "Pricing",
        **fixed,
    }
    return pd.DataFrame(
        [
            {"ResponseID": f"{prefix}{number}", "Carrier": carrier, "Score": value, **base}
            for number, (carrier, scores) in enumerate(responses)
            for value in scores
        ]
    ).astype({"Score": float})


def report(current: pd.DataFrame, prior: pd.DataFrame | None = None) -> Report | None:
    before = current.iloc[0:0] if prior is None else prior
    peers = frozenset(current["Carrier"]) | {"Own"}
    data = SurveyData(current, before, {("Peru", "Own"): peers})
    return build_report(data, "Peru", "Own", SECTIONS)


@pytest.mark.parametrize(
    ("value", "digits", "expected"),
    [(2.5, 0, 3), (0.285, 2, 0.29), (-2.5, 0, -3), (7.05, 1, 7.1), (6.449, 1, 6.4)],
)
def test_rounds_like_excel(value: float, digits: int, expected: float) -> None:
    assert xl_round(value, digits) == expected


def test_peer_average_is_pooled_and_includes_the_carrier() -> None:
    rows = survey([("Own", [8, 8, 8, 8]), ("A", [2]), ("B", [5])])
    result = score(rows, "Own")
    assert result is not None
    assert result.peer_avg == 6.5  # 39 / 6 scores. An average of averages would be 5.
    assert (result.peer_high, result.peer_low, result.carrier) == (8, 2, 8)


def test_blank_scores_do_not_count_as_responses() -> None:
    result = score(survey([("Own", [6, None]), ("Own", [None])]), "Own")
    assert result is not None
    assert (result.carrier, result.responses) == (6, 1)


@pytest.mark.parametrize(("responses", "exists"), [(4, False), (5, True)])
def test_carrier_needs_five_responses(responses: int, exists: bool) -> None:
    result = report(survey([("Own", [7, 7, 7])] * responses + [("A", [6])] * 9))
    assert (result is not None) is exists


def test_section_below_five_responses_is_hidden_but_counts_are_not() -> None:
    marine = survey([("Own", [7])] * 5 + [("A", [6])] * 5)
    claims = survey([("Own", [7])] * 4, "C", Section="Claims", SurveyPractice="Motor")
    result = report(pd.concat([marine, claims]))
    assert result is not None
    assert list(result.score_slides) == [9, 11]
    assert list(result.score_slides[9].items) == ["Underwriting"]
    assert [(c.name, c.carrier) for c in result.counts["SurveyPractice"]] == [
        ("Marine", 5),
        ("Motor", 4),
    ]
    assert [row.name for row in result.practices] == ["Marine", ALL_LINES]


def test_small_prior_year_still_gives_yoy_and_rank_change() -> None:
    current = survey([("Own", [8])] * 5 + [("A", [7])] * 5 + [("B", [6])])
    prior = survey([("Own", [6]), ("A", [7]), ("B", [8])], "P")
    result = report(current, prior)
    assert result is not None
    row = result.practices[-1]
    cell = row.cells[OVERALL]
    assert (row.yoy_responses, cell.yoy) == (4, 2)
    assert (cell.rank, cell.change, cell.quartile) == (1, 2, 1)


def test_no_prior_year_gives_no_yoy() -> None:
    result = report(survey([("Own", [8])] * 5 + [("A", [7])]))
    assert result is not None
    cell = result.practices[-1].cells[OVERALL]
    assert (result.practices[-1].yoy_responses, cell.yoy, cell.change) == (None, None, None)


def test_tied_carriers_share_the_better_rank() -> None:
    result = report(survey([("Own", [6])] * 5 + [("A", [6]), ("B", [9])]))
    assert result is not None
    cell = result.practices[-1].cells[OVERALL]
    assert (cell.rank, cell.last_rank, cell.quartile) == (2, 2, 2)


@pytest.mark.parametrize(
    ("own", "quartile"),
    [(9, 1), (8, 1), (7, 2), (6, 2), (5, 3), (4, 4), (3, 4)],
)
def test_quartile_uses_percentiles_of_the_peer_scores(own: int, quartile: int) -> None:
    """Averages 3 to 9: the cut-offs are 7.5, 6 and 4.5."""
    peers = [(f"P{value}", [value]) for value in range(3, 10) if value != own]
    result = report(survey([("Own", [own])] * 5 + peers))
    assert result is not None
    assert result.practices[-1].cells[OVERALL].quartile == quartile


def test_eleventh_category_moves_to_others() -> None:
    parts = [
        survey([("Own", [7])] * (12 - i) + [("A", [7])] * 2, f"{i}-", SurveyPractice=f"P{i:02d}")
        for i in range(12)
    ]
    counts = category_counts(pd.concat(parts), "SurveyPractice", "Own")
    assert [item.name for item in counts] == [f"P{i:02d}" for i in range(10)] + ["Others"]
    assert counts[0] == CategoryCount("P00", 12, 14 / 2)
    assert counts[-1] == CategoryCount("Others", 2 + 1, (3 + 4) / 2)


@pytest.mark.parametrize("own_others", ["Others", "Other", "OTHERS"])
def test_survey_practice_named_others_does_not_use_one_of_the_ten_places(own_others: str) -> None:
    names = [f"P{i:02d}" for i in range(12)]
    parts = [
        survey([("Own", [7])] * (20 - i), f"{i}-", SurveyPractice=name)
        for i, name in enumerate([names[0], own_others, *names[1:]])
    ]
    counts = category_counts(pd.concat(parts), "SurveyPractice", "Own")
    assert [item.name for item in counts] == [*names[:10], "Others"]
    assert counts[-1].carrier == 19 + 9 + 8  # Its own 19, then P10 and P11


def test_charts_and_cards_average_only_the_carriers_present_in_the_category() -> None:
    rows = pd.concat(
        [
            survey([("Own", [7])] * 5 + [("A", [7])] * 3, "M"),
            survey([("A", [7])] * 4 + [("B", [7])] * 2, "E", SurveyPractice="Energy"),
            survey([("C", [7])], "S", SurveyPractice="Surety", SurveySegment="Large"),
        ]
    )
    result = report(rows)
    assert result is not None
    assert result.counts["SurveyPractice"] == (
        CategoryCount("Marine", 5, 8 / 2),
        CategoryCount("Energy", 0, 6 / 2),
        CategoryCount("Surety", 0, 1),
    )
    assert result.counts["SurveySegment"] == (
        CategoryCount("Risk", 5, 14 / 3),
        CategoryCount("Large", 0, 1),
    )
    marine, risk = result.cards[:2]
    assert (marine.name, marine.peer_share) == ("Marine", 100 * (8 / 2) / 8)
    assert (risk.name, risk.peer_share) == ("Risk", 100 * (14 / 3) / 14)


@pytest.mark.parametrize("offices", [4, 5, 6, 12])
def test_office_chart_shows_the_top_five_without_others(offices: int) -> None:
    parts = [
        survey([("Own", [7])] * (20 - i) + [("A", [7])], f"{i}-", Level5Descr=f"City {i:02d}")
        for i in range(offices)
    ]
    result = report(pd.concat(parts))
    assert result is not None
    shown = [item.name for item in result.counts["Level5Descr"]]
    assert shown == [f"City {i:02d}" for i in range(min(offices, 5))]


def test_grouped_practices_count_each_present_carrier_once() -> None:
    parts = [survey([("Own", [7])] * 9, f"{i}-", SurveyPractice=f"P{i:02d}") for i in range(10)]
    parts += [
        survey([("Own", [7])] + [("A", [7])] * 4 + [("B", [7])], "X", SurveyPractice="X"),
        survey([("A", [7])] * 3, "Y", SurveyPractice="Y"),
    ]
    counts = category_counts(pd.concat(parts), "SurveyPractice", "Own")
    assert counts[-1] == CategoryCount("Others", 1, 9 / 3)


@pytest.mark.parametrize("last", ["X", "Others"])
def test_others_is_left_out_when_the_carrier_has_no_responses_in_it(last: str) -> None:
    names = [f"P{i:02d}" for i in range(10)]
    parts = [survey([("Own", [7])] * 2, f"{name}-", SurveyPractice=name) for name in names]
    parts.append(survey([("A", [7])] * 4, "X", SurveyPractice=last))
    counts = category_counts(pd.concat(parts), "SurveyPractice", "Own")
    assert [item.name for item in counts] == names


def test_card_shares_and_role_when_there_is_one_city() -> None:
    own = survey([("Own", [7])] * 3), survey([("Own", [7])] * 2, "M", SurveyPractice="Motor")
    peer = survey([("A", [7])] * 1, "X"), survey([("A", [7])] * 4, "Y", SurveyPractice="Motor")
    result = report(pd.concat([*own, *peer]))
    assert result is not None
    assert result.country_participants == 10
    assert result.country_share == 50  # 5 of the country's 10 responses
    practice = result.cards[0]
    assert (practice.name, practice.share, practice.peer_share) == ("Marine", 75, 50)
    assert result.cards[2].name == "Client"  # Role, because Lima is the only city


def test_card_share_counts_carriers_outside_the_peer_set() -> None:
    rows = survey([("Own", [7])] * 5 + [("A", [7])] * 3 + [("Outside", [7])] * 12)
    data = SurveyData(rows, rows.iloc[0:0], {("Peru", "Own"): frozenset({"Own", "A"})})
    result = build_report(data, "Peru", "Own", SECTIONS)
    assert result is not None
    card = result.cards[0]
    assert (card.share, card.peer_share) == (25, 20)  # 5 of 20, and an average of 4 of 20


@pytest.mark.parametrize(
    ("variance", "band"),
    [(0, 0), (0.2, 0), (0.21, 1), (0.5, 2), (0.99, 2), (1, 3), (-0.2, 0), (-0.21, -1), (-0.5, -2),
     (-1, -3)],
)  # fmt: skip
def test_variance_bands(variance: float, band: int) -> None:
    assert variance_band(variance) == band


def test_band_limit_ignores_binary_noise() -> None:
    assert 7.2 - 7.0 > 0.2
    assert variance_band(difference(7.2, 7.0)) == 0


def test_composition_sentence() -> None:
    counts = [
        CategoryCount("Lima", 6, 5),
        CategoryCount("Cusco", 4, 9),
        CategoryCount("Others", 1, 99),
    ]
    text = "".join(part for part, _ in composition(counts, "Own", 11))
    assert text == (
        "Lima drives 54.5% of responses for Own (6 out of 11), with Cusco showing the largest "
        "difference versus the average peer response."
    )


def test_observations_with_and_without_notable_gaps() -> None:
    def item(own: float, peers: float) -> PeerScore:
        return PeerScore(own, peers, 9, 1, 10)

    notable = ScoreSlide(11, item(7, 6.4), {"Pricing": item(8, 7), "Capacity": item(5, 5.25)})
    assert observations(notable, "Own", "Underwriting") == (
        "Own scores 7.0 for Underwriting, above the peer average of 6.4. The strongest result "
        "against peers is Pricing (8.0 vs 7.0). The largest gap to peers is Capacity (5.0 vs 5.3)."
    )
    level = ScoreSlide(9, item(7, 7), {"Underwriting": item(7, 6.8)})
    assert observations(level, "Own", "overall performance").endswith(
        "No section is more than 0.2 above the peer average. "
        "No section is more than 0.2 below the peer average."
    )


def test_blank_city_is_not_a_city_and_is_never_the_headline() -> None:
    lima = survey([("Own", [7])] * 3)
    blank = survey(
        [("Own", [7])] * 7, "B", Level5Descr="Not specified", SurveySegment="Not specified"
    )
    result = report(pd.concat([lima, blank]))
    assert result is not None
    assert [card.name for card in result.cards] == ["Marine", "Risk", "Client"]
    assert result.cards[1].share == 100  # All of the country's Risk responses
    sentence = composition(result.counts["SurveySegment"], "Own", result.responses)
    assert sentence[0][0] == "Risk"


def test_practices_sort_without_regard_to_case_and_claims_has_no_row() -> None:
    names = ("CE/CM", "Casualty", "CLAIMS")
    parts = [survey([("Own", [7])] * 5, name, SurveyPractice=name) for name in names]
    result = report(pd.concat(parts))
    assert result is not None
    assert [row.name for row in result.practices] == ["Casualty", "CE/CM", ALL_LINES]
