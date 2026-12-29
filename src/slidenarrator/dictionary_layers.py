from __future__ import annotations

from pathlib import Path

from .project import ProjectConfig, load_project_config
from .pronunciation import (
    PronunciationDictionary,
    load_pronunciation_dictionary,
)


def load_dictionary_layers(
    config: ProjectConfig | None = None,
) -> PronunciationDictionary:
    project = config or load_project_config()
    paths = (
        project.common_dictionary,
        *project.discipline_dictionaries,
        *project.lecture_dictionaries,
    )
    merged_by_id = {}
    aliases: dict[str, str] = {}

    for path in paths:
        if not path.is_file():
            raise FileNotFoundError(f"Pronunciation dictionary not found: {path}")
        layer = load_pronunciation_dictionary(path)
        for entry in layer.entries:
            previous = merged_by_id.get(entry.id)
            if previous is not None:
                for alias in previous.aliases:
                    aliases.pop(alias, None)
                del merged_by_id[entry.id]

            surface_owner = next(
                (
                    current.id
                    for current in merged_by_id.values()
                    if current.surface == entry.surface
                ),
                None,
            )
            if surface_owner is not None:
                raise ValueError(
                    f"Pronunciation surface {entry.surface!r} is used by both "
                    f"{surface_owner!r} and {entry.id!r}."
                )
            for alias in entry.aliases:
                alias_owner = aliases.get(alias)
                if alias_owner is not None:
                    raise ValueError(
                        f"Pronunciation alias {alias!r} is used by both "
                        f"{alias_owner!r} and {entry.id!r}."
                    )
                aliases[alias] = entry.id
            merged_by_id[entry.id] = entry

    if not merged_by_id:
        raise ValueError("The configured pronunciation dictionary layers are empty.")
    return PronunciationDictionary(tuple(merged_by_id.values()))


def dictionary_paths_for_project(
    config: ProjectConfig | None = None,
) -> tuple[Path, ...]:
    project = config or load_project_config()
    return (
        project.common_dictionary,
        *project.discipline_dictionaries,
        *project.lecture_dictionaries,
    )
