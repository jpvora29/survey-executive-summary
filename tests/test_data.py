"""Input checks: bad files must stop the run with a message that says what to fix."""

import shutil
from pathlib import Path

import pandas as pd
import pytest

from survey_report.data import Config, DataError, load_config, load_data

ROOT = Path(__file__).parent.parent
CONFIG_TEXT = (ROOT / "config.yaml").read_text(encoding="utf-8")
SURVEY = "2026 Processed Data.csv"


@pytest.fixture
def config(tmp_path: Path) -> Config:
    """The project config, pointed at a small editable copy of the test data."""
    (tmp_path / "test_data").mkdir()
    for source in (ROOT / "test_data").glob("* Processed Data.csv"):
        frame = pd.read_csv(source, dtype=str, keep_default_na=False)
        frame[frame["SurveyCountry"] == "Argentina"].to_csv(
            tmp_path / "test_data" / source.name, index=False
        )
    shutil.copy(ROOT / "test_data" / "Peer Practice Data.xlsx", tmp_path / "test_data")
    shutil.copy(ROOT / "config.yaml", tmp_path)
    (tmp_path / "template").mkdir()
    shutil.copy(ROOT / "template" / "Executive Summary_V8.pptx", tmp_path / "template")
    return load_config(tmp_path / "config.yaml")


def edit(config: Config, column: str, value: str) -> None:
    frame = pd.read_csv(config.survey, dtype=str, keep_default_na=False)
    frame.loc[0, column] = value
    frame.to_csv(config.survey, index=False)


def test_names_are_unified_and_email_is_not_loaded(config: Config) -> None:
    data = load_data(config)
    assert data.current["Carrier"].nunique() == 8
    assert "EmailAddress" not in data.current
    assert data.peer_sets[("Argentina", "Test Carrier 01")] >= {"Test Carrier 01"}


@pytest.mark.parametrize(
    ("column", "value", "message"),
    [
        ("Section", "Underwritng", "Underwritng"),
        ("Score", "good", "not numbers"),
        ("Score", "10", "1 to 9"),
        ("ResponseID", " ", "no ResponseID"),
    ],
)
def test_bad_values_stop_the_run(config: Config, column: str, value: str, message: str) -> None:
    edit(config, column, value)
    with pytest.raises(DataError, match=message):
        load_data(config)


def test_missing_column_is_named(config: Config) -> None:
    pd.read_csv(config.survey, dtype=str).drop(columns="Attribute").to_csv(config.survey)
    with pytest.raises(DataError, match="Attribute"):
        load_data(config)


def test_excel_ansi_encoding_is_read(config: Config) -> None:
    edit(config, "Level5Descr", "São Paulo")
    text = config.survey.read_text(encoding="utf-8")
    config.survey.write_bytes(text.encode("cp1252"))
    assert "São Paulo" in set(load_data(config).current["Level5Descr"])


def test_renamed_prior_section_is_reported(config: Config) -> None:
    assert config.prior_survey is not None
    text = config.prior_survey.read_text(encoding="utf-8")
    config.prior_survey.write_text(text.replace("Loss Control", "Loss Ctrl"), encoding="utf-8")
    general = [issue.message for issue in load_data(config).issues if not issue.carrier]
    assert general == ["Sections with no 2025 data (new, or spelled differently): Loss Control."]


@pytest.mark.parametrize(
    ("old", "new", "message"),
    [
        ("Executive Summary_V8", "Executive Summary_V9", "template was not found"),
        ("survey_year: 2026", "survey_year: soon", "not filled in correctly"),
        ("slide1:\n  date", "slide1:\nother:\n  date", "not filled in correctly"),
        ("slide4:", "slide5:", "no setting 'slide4'"),
        ("files:", "files: [", "not filled in correctly"),
    ],
)
def test_bad_settings_are_explained(tmp_path: Path, old: str, new: str, message: str) -> None:
    text = (ROOT / "config.yaml").read_text(encoding="utf-8")
    assert old in text
    path = tmp_path / "config.yaml"
    path.write_text(text.replace(old, new, 1), encoding="utf-8")
    (tmp_path / "template").mkdir()
    shutil.copy(ROOT / "template" / "Executive Summary_V8.pptx", tmp_path / "template")
    with pytest.raises(DataError, match=message):
        load_config(path)


def test_empty_survey_file_is_explained(config: Config) -> None:
    config.survey.write_text("")
    with pytest.raises(DataError, match="not a readable CSV"):
        load_data(config)


def test_renamed_peer_sheet_is_explained(config: Config) -> None:
    pd.DataFrame({"Country": []}).to_excel(config.peers, sheet_name="Peers")
    with pytest.raises(DataError, match="Sheet1"):
        load_data(config)


def test_left_out_attributes_lose_their_scores_but_keep_their_responses(config: Config) -> None:
    data = load_data(config)
    for rows in (data.current, data.prior):
        left_out = rows[rows["Attribute"].str.startswith("Global")]
        assert set(left_out["Section"]) == {"Underwriting", "Policy Administration"}
        assert left_out["Score"].isna().all()


def test_misspelled_left_out_attribute_is_reported(config: Config) -> None:
    text = config.survey.read_text(encoding="utf-8")
    config.survey.write_text(text.replace("Global Capabilities", "Global Capability"), "utf-8")
    general = [issue.message for issue in load_data(config).issues if not issue.carrier]
    assert len(general) == 1
    assert general[0].startswith("'Global Capabilities' should be left out of Underwriting")


def test_open_template_is_explained(config: Config, monkeypatch: pytest.MonkeyPatch) -> None:
    def locked(path: Path, mode: str) -> None:
        raise PermissionError(path)

    monkeypatch.setattr(Path, "open", locked)
    monkeypatch.setattr(Path, "read_text", lambda path, encoding: CONFIG_TEXT)
    with pytest.raises(DataError, match="is open in another program"):
        load_config(config.survey.parent.parent / "config.yaml")
