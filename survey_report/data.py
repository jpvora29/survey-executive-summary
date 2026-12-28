"""Loads the config, survey files and peer file, and checks them before any calculation."""

from collections.abc import Collection, Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from zipfile import BadZipFile

import pandas as pd
import yaml

SECTION_SLIDES = (11, 12, 13, 14, 15, 16)
MIN_LISTED_PEERS = 5
NOT_SPECIFIED = "Not specified"

# Survey columns the report needs. Others, such as EmailAddress, are never loaded.
TEXT_COLUMNS = (
    "ResponseID",
    "SurveyCountry",
    "Carrier",
    "SurveyPractice",
    "SurveySegment",
    "SurveyRole",
    "Level5Descr",
    "Section",
    "Attribute",
)
SURVEY_COLUMNS = (*TEXT_COLUMNS, "Score", "Survey_Year")
PEER_COLUMNS = ("Country", "Carrier", "Overall Peers", "Practice Group")


class DataError(Exception):
    """The inputs cannot produce a correct report. The message says what to fix."""


# Attributes left out of every score, by section. Upper and lower case do not matter.
EXCLUDED_ATTRIBUTES = {
    "Underwriting": "Global Capabilities",
    "Policy Administration": "Global Service Standards",
}


@dataclass(frozen=True)
class Config:
    survey_year: int
    survey: Path
    prior_survey: Path | None
    peers: Path
    template: Path
    output: Path
    cover_date: str
    participants: str
    response_rate: str
    duration: str
    gwp: str
    sections: Mapping[int, str]


@dataclass(frozen=True)
class Issue:
    """Something to check. An empty country and carrier means it concerns the whole run."""

    message: str
    country: str = ""
    carrier: str = ""
    severity: str = "Warning"


@dataclass(frozen=True)
class SurveyData:
    current: pd.DataFrame
    prior: pd.DataFrame
    # (country, carrier) -> peer set, always including the carrier itself.
    peer_sets: Mapping[tuple[str, str], frozenset[str]]
    issues: tuple[Issue, ...] = ()


def _key(name: object) -> str:
    """Spelling used to compare names: single spaces, no case."""
    return " ".join(str(name).split()).casefold()


def load_config(path: Path) -> Config:
    base = path.resolve().parent
    try:
        raw: dict[str, Any] = yaml.safe_load(path.read_text(encoding="utf-8"))
        files, slide4 = raw["files"], raw["slide4"]
        prior = files["prior_survey"]
        config = Config(
            survey_year=int(raw["survey_year"]),
            survey=base / files["survey"],
            prior_survey=base / prior if prior else None,
            peers=base / files["peers"],
            template=base / files["template"],
            output=base / files["output"],
            cover_date=str(raw["slide1"]["date"]),
            participants=str(slide4["participants"]),
            response_rate=str(slide4["response_rate"]),
            duration=str(slide4["duration"]),
            gwp=str(slide4["gwp"]),
            sections={int(slide): str(name) for slide, name in raw["sections"].items()},
        )
    except KeyError as error:
        raise DataError(f"{path.name} has no setting {error}.") from error
    except (AttributeError, TypeError, ValueError, yaml.YAMLError) as error:
        raise DataError(f"{path.name} is not filled in correctly: {error}") from error
    if tuple(sorted(config.sections)) != SECTION_SLIDES:
        raise DataError(f"{path.name}: 'sections' must list slides 11 to 16.")
    if not config.template.is_file():
        raise DataError(f"The template was not found: {config.template}")
    try:
        config.template.open("rb").close()
    except PermissionError as error:
        raise DataError(
            f"{config.template.name} is open in another program. Close it and run again."
        ) from error
    return config


def count_responses(rows: pd.DataFrame) -> int:
    """Unique responses. A response has one row per question, so never count rows."""
    return len(set(rows["ResponseID"]))


def _is_survey_column(column: str) -> bool:
    return column in SURVEY_COLUMNS


def _read_survey(path: Path, year: int) -> pd.DataFrame:
    frame = None
    # Excel saves CSV files as cp1252 unless UTF-8 is chosen.
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            frame = pd.read_csv(
                path,
                usecols=_is_survey_column,
                dtype=str,
                keep_default_na=False,
                encoding=encoding,
            )
            break
        except UnicodeDecodeError:
            continue
        except ValueError as error:  # Includes the pandas errors for empty or broken files
            raise DataError(f"{path.name} is not a readable CSV file: {error}") from error
    if frame is None:
        raise DataError(f"{path.name} is not a readable CSV file.")
    if missing := [column for column in SURVEY_COLUMNS if column not in frame.columns]:
        raise DataError(f"{path.name} is missing columns: {', '.join(missing)}.")

    frame = frame[pd.to_numeric(frame["Survey_Year"], errors="coerce") == year].copy()
    if frame.empty:
        raise DataError(f"{path.name} has no rows for {year}.")

    for column in TEXT_COLUMNS:
        frame[column] = frame[column].str.split().str.join(" ")
    is_blank = (frame[["ResponseID", "Carrier", "SurveyCountry"]] == "").any(axis=1)
    if blank := len(frame[is_blank]):
        raise DataError(f"{path.name} has {blank} rows with no ResponseID, Carrier or country.")

    score = pd.to_numeric(frame["Score"].str.strip(), errors="coerce")
    if unreadable := len(frame[score.isna() & (frame["Score"].str.strip() != "")]):
        raise DataError(f"{path.name} has {unreadable} scores that are not numbers.")
    if outside := len(frame[score.notna() & ~score.between(1, 9)]):
        raise DataError(f"{path.name} has {outside} scores outside the 1 to 9 scale.")
    frame["Score"] = score
    return frame.drop(columns="Survey_Year")


def _most_common(names: pd.Series) -> str:
    return str(names.value_counts().index[0])


def _unify(column: pd.Series, preferred: Mapping[str, str]) -> pd.Series:
    """Give every spelling of a name one form: the preferred one, else the most common."""
    keys = column.map(_key)
    common = column.groupby(keys).agg(_most_common)
    names: dict[str, str] = {str(k): str(v) for k, v in common.items()}
    names |= {**preferred, "": NOT_SPECIFIED}
    return keys.map(names)


def _read_peers(path: Path) -> pd.DataFrame:
    try:
        frame = pd.read_excel(path, sheet_name="Sheet1", dtype=str, keep_default_na=False)
    except (ValueError, BadZipFile) as error:
        raise DataError(f"{path.name} is not readable: {error}") from error
    if missing := [column for column in PEER_COLUMNS if column not in frame.columns]:
        raise DataError(f"{path.name} is missing columns: {', '.join(missing)}.")
    frame = frame[list(PEER_COLUMNS)].copy()
    for column in PEER_COLUMNS:
        frame[column] = frame[column].str.split().str.join(" ")
    return frame[(frame["Country"] != "") & (frame["Carrier"] != "")]


def _peer_sets(peers: pd.DataFrame) -> dict[tuple[str, str], frozenset[str]]:
    return {
        (str(country), str(carrier)): frozenset(
            (set(rows["Overall Peers"]) - {""}) | {str(carrier)}
        )
        for (country, carrier), rows in peers.groupby(["Country", "Carrier"])
    }


def is_excluded(rows: pd.DataFrame) -> pd.Series:
    """Mark the rows of the attributes that no report uses."""
    excluded = pd.Series(False, index=rows.index)
    for section, attribute in EXCLUDED_ATTRIBUTES.items():
        excluded |= (rows["Section"].str.casefold() == section.casefold()) & (
            rows["Attribute"].str.casefold() == attribute.casefold()
        )
    return excluded


def _find_issues(
    current: pd.DataFrame,
    prior: pd.DataFrame,
    sets: Mapping[tuple[str, str], frozenset[str]],
    listed_practices: Collection[str],
    year: int,
) -> list[Issue]:
    """Problems that do not stop the run but can leave a report incomplete or wrong."""
    issues = []
    if unmatched := set(current["SurveyPractice"]) - set(listed_practices):
        issues.append(Issue(f"Practices not in the peer file: {', '.join(sorted(unmatched))}."))
    left_out = set(current.loc[is_excluded(current), "Section"])
    for section, attribute in EXCLUDED_ATTRIBUTES.items():
        if section not in left_out:
            text = (
                f"'{attribute}' should be left out of {section}, but the {year} survey file has "
                "no such attribute. If it is spelled differently, it is still in the scores."
            )
            issues.append(Issue(text))
    if prior.empty:
        issues.append(Issue("No prior-year file is set, so every YoY value shows '-'."))
    else:
        for column, label in (("Section", "Sections"), ("SurveyPractice", "Practices")):
            if new := set(current[column]) - set(prior[column]):
                names = ", ".join(sorted(new))
                issues.append(
                    Issue(
                        f"{label} with no {year - 1} data (new, or spelled differently): {names}."
                    )
                )

    def missing(frame: pd.DataFrame, country: str, names: Collection[str]) -> str:
        present = set(frame.loc[frame["SurveyCountry"] == country, "Carrier"])
        return ", ".join(sorted(set(names) - present))

    for (country, carrier), peer_set in sets.items():
        others = peer_set - {carrier}
        if len(others) < MIN_LISTED_PEERS:
            issues.append(Issue(f"The peer file lists only {len(others)} peers.", country, carrier))
        if absent := missing(current, country, others):
            text = f"Peers with no {year} responses in this country: {absent}."
            issues.append(Issue(text, country, carrier))
        if not prior.empty and (absent := missing(prior, country, others)):
            text = (
                f"Peers with no {year - 1} responses in this country (new, or spelled "
                f"differently), which can affect rank changes: {absent}."
            )
            issues.append(Issue(text, country, carrier))
    return issues


def load_data(config: Config) -> SurveyData:
    peers = _read_peers(config.peers)
    carriers = pd.concat([peers["Carrier"], peers["Overall Peers"]])
    known = {
        "SurveyCountry": {_key(name): name for name in peers["Country"]},
        "Carrier": {_key(name): name for name in carriers if name},
        "SurveyPractice": {_key(name): name for name in peers["Practice Group"] if name},
        "Section": {_key(name): name for name in config.sections.values()},
    }
    peers["Country"] = [known["SurveyCountry"][_key(name)] for name in peers["Country"]]
    for column in ("Carrier", "Overall Peers"):
        peers[column] = [known["Carrier"].get(_key(name), "") for name in peers[column]]

    current = _read_survey(config.survey, config.survey_year)
    if config.prior_survey is None:
        prior = current.iloc[0:0].copy()
    else:
        prior = _read_survey(config.prior_survey, config.survey_year - 1)

    # Unify both years together so that a name is spelled the same way in each.
    both = pd.concat([current, prior], keys=["current", "prior"])
    for column in TEXT_COLUMNS[1:]:
        both[column] = _unify(both[column], known.get(column, {}))
    split = len(current)
    current, prior = both.iloc[:split].droplevel(0), both.iloc[split:].droplevel(0)

    found = set(current["Section"])
    if unknown := found.symmetric_difference(config.sections.values()):
        raise DataError(
            "Section names in the config and the survey data do not match: "
            f"{', '.join(sorted(unknown))}."
        )
    # Blank the scores instead of dropping the rows, so that response counts do not change.
    current = current.assign(Score=current["Score"].mask(is_excluded(current)))
    prior = prior.assign(Score=prior["Score"].mask(is_excluded(prior)))
    sets = _peer_sets(peers)
    practices = known["SurveyPractice"].values()
    issues = _find_issues(current, prior, sets, list(practices), config.survey_year)
    return SurveyData(current, prior, sets, tuple(issues))
