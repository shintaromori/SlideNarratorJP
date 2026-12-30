from __future__ import annotations

import hashlib
import math
import re
import tomllib
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Literal

from .core import project_root

ReadingMode = Literal["japanese", "kana"]


@dataclass(frozen=True)
class ProjectConfig:
    root: Path
    config_path: Path
    input_dir: Path
    output_dir: Path
    work_dir: Path
    common_dictionary: Path
    discipline_dictionaries: tuple[Path, ...]
    lecture_dictionaries: tuple[Path, ...]
    target_minutes: float
    reading_mode: ReadingMode = "japanese"


def _table(config: dict[str, Any], name: str) -> dict[str, Any]:
    value = config.get(name, {})
    if not isinstance(value, dict):
        raise ValueError(f"Config section [{name}] must be a table.")
    return value


def _project_path(root: Path, value: str, label: str) -> Path:
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{label} cannot be empty.")
    path = Path(value).expanduser()
    return (path if path.is_absolute() else root / path).resolve()


def _dictionary_paths(
    root: Path,
    dictionaries: dict[str, Any],
    key: str,
) -> tuple[Path, ...]:
    value = dictionaries.get(key, [])
    if not isinstance(value, list) or not all(
        isinstance(item, str) and item.strip() for item in value
    ):
        raise ValueError(f"[dictionaries].{key} must be an array of non-empty paths.")
    return tuple(_project_path(root, item, f"[dictionaries].{key}") for item in value)


def load_project_config(config_path: Path | None = None) -> ProjectConfig:
    path = (config_path or project_root() / "config.toml").expanduser().resolve()
    with path.open("rb") as config_file:
        raw = tomllib.load(config_file)

    allowed_sections = {
        "voicevox",
        "timing",
        "english_tts",
        "paths",
        "dictionaries",
        "workflow",
    }
    unknown_sections = set(raw) - allowed_sections
    if unknown_sections:
        raise ValueError(
            f"Unknown config section(s): {', '.join(sorted(unknown_sections))}"
        )

    root = path.parent
    paths = _table(raw, "paths")
    unknown_paths = set(paths) - {"input", "output", "work"}
    if unknown_paths:
        raise ValueError(f"Unknown key(s) in [paths]: {', '.join(sorted(unknown_paths))}")

    dictionaries = _table(raw, "dictionaries")
    unknown_dictionaries = set(dictionaries) - {"common", "discipline", "lecture"}
    if unknown_dictionaries:
        raise ValueError(
            "Unknown key(s) in [dictionaries]: "
            + ", ".join(sorted(unknown_dictionaries))
        )
    common_value = dictionaries.get("common", "dictionaries/common.json")
    if not isinstance(common_value, str):
        raise ValueError("[dictionaries].common must be a path string.")

    workflow = _table(raw, "workflow")
    unknown_workflow = set(workflow) - {"target_minutes", "reading_mode"}
    if unknown_workflow:
        raise ValueError(
            f"Unknown key(s) in [workflow]: {', '.join(sorted(unknown_workflow))}"
        )
    target_minutes = workflow.get("target_minutes", 0)
    if (
        isinstance(target_minutes, bool)
        or not isinstance(target_minutes, (int, float))
        or not math.isfinite(target_minutes)
        or target_minutes < 0
    ):
        raise ValueError("[workflow].target_minutes must be a finite number >= 0.")
    configured_mode = workflow.get("reading_mode", "japanese")
    if configured_mode == "japanese":
        reading_mode: ReadingMode = "japanese"
    elif configured_mode == "kana":
        reading_mode = "kana"
    else:
        raise ValueError("[workflow].reading_mode must be 'japanese' or 'kana'.")

    return ProjectConfig(
        root=root,
        config_path=path,
        input_dir=_project_path(root, paths.get("input", "Input"), "[paths].input"),
        output_dir=_project_path(root, paths.get("output", "Output"), "[paths].output"),
        work_dir=_project_path(root, paths.get("work", "Work"), "[paths].work"),
        common_dictionary=_project_path(root, common_value, "[dictionaries].common"),
        discipline_dictionaries=_dictionary_paths(root, dictionaries, "discipline"),
        lecture_dictionaries=_dictionary_paths(root, dictionaries, "lecture"),
        target_minutes=float(target_minutes),
        reading_mode=reading_mode,
    )


def discover_input_files(input_dir: Path) -> list[Path]:
    if not input_dir.is_dir():
        raise FileNotFoundError(f"Input directory does not exist: {input_dir}")
    return sorted(
        (
            path
            for path in input_dir.iterdir()
            if path.is_file()
            and path.suffix.casefold() == ".pptx"
            and not path.name.startswith("~$")
        ),
        key=lambda path: path.name.casefold(),
    )


def resolve_input_file(config: ProjectConfig, requested: Path | None) -> Path:
    if requested is not None:
        path = requested.expanduser()
        if not path.is_absolute():
            path = config.root / path
        path = path.resolve()
        if not path.is_file() or path.suffix.casefold() != ".pptx":
            raise FileNotFoundError(f"Input PPTX does not exist: {path}")
        return path

    candidates = discover_input_files(config.input_dir)
    if not candidates:
        raise FileNotFoundError(f"No PPTX files found in {config.input_dir}")
    if len(candidates) > 1:
        names = ", ".join(path.name for path in candidates)
        raise ValueError(f"Multiple input PPTX files found; specify one with --pptx: {names}")
    return candidates[0].resolve()


def work_slug(input_path: Path) -> str:
    stem = re.sub(r"[^\w.-]+", "-", input_path.stem, flags=re.UNICODE).strip("-.")
    if not stem:
        stem = "lecture"
    identity = hashlib.sha256(str(input_path.resolve()).encode("utf-8")).hexdigest()[:8]
    return f"{stem[:80]}-{identity}"
