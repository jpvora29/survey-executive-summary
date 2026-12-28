"""Rule-based sentences for slide 7 and the observations. The wording is in output_template.md."""

from collections.abc import Sequence

from survey_report.metrics import (
    CategoryCount,
    ScoreSlide,
    difference,
    without_blanks,
    xl_round,
)

NOTABLE = 0.2


def variance_band(variance: float) -> int:
    """Position on the peer benchmarking scale: -3 (furthest below) to 3, where 0 is in line."""
    size = abs(variance)
    band = 0 if size <= NOTABLE else 1 if size < 0.5 else 2 if size < 1 else 3
    return band if variance > 0 else -band


WORDING = {
    3: "well above",
    2: "above",
    1: "slightly above",
    0: "in line with",
    -1: "slightly below",
    -2: "below",
    -3: "well below",
}


def composition(
    counts: Sequence[CategoryCount], carrier: str, responses: int
) -> list[tuple[str, bool]]:
    """Slide 7 sentence as (text, is bold) parts."""
    by_name = {item.name: item for item in counts}
    named = [by_name[name] for name in without_blanks(by_name)]
    top = named[0]  # Already sorted by count, then name
    gap = max(named, key=lambda item: abs(difference(item.carrier, item.peer_avg)))
    share = xl_round(100 * top.carrier / responses, 1)
    return [
        (top.name, True),
        (f" drives {share:.1f}% of responses for ", False),
        (carrier, True),
        (f" ({top.carrier} out of {responses}), with ", False),
        (gap.name, True),
        (" showing the largest difference versus the average peer response.", False),
    ]


def observations(content: ScoreSlide, carrier: str, scope: str) -> str:
    def shown(value: float) -> str:
        return f"{xl_round(value, 1):.1f}"

    overall = content.overall
    kind = "section" if content.slide == 9 else "attribute"
    best_name, best = max(content.items.items(), key=lambda item: item[1].variance)
    worst_name, worst = min(content.items.items(), key=lambda item: item[1].variance)

    level = WORDING[variance_band(overall.variance)]
    first = (
        f"{carrier} scores {shown(overall.carrier)} for {scope}, "
        f"{level} the peer average of {shown(overall.peer_avg)}."
    )
    if best.variance > NOTABLE:
        second = (
            f"The strongest result against peers is {best_name} "
            f"({shown(best.carrier)} vs {shown(best.peer_avg)})."
        )
    else:
        second = f"No {kind} is more than {NOTABLE} above the peer average."
    if worst.variance < -NOTABLE:
        third = (
            f"The largest gap to peers is {worst_name} "
            f"({shown(worst.carrier)} vs {shown(worst.peer_avg)})."
        )
    else:
        third = f"No {kind} is more than {NOTABLE} below the peer average."
    return " ".join((first, second, third))
