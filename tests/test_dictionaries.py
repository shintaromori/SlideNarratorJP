from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from slidenarrator.dictionary_layers import load_dictionary_layers
from slidenarrator.project import ProjectConfig


def _entry(
    entry_id: str,
    surface: str,
    alias: str,
    accent_type: int = 0,
) -> dict[str, object]:
    return {
        "id": entry_id,
        "surface": surface,
        "pronunciation": surface,
        "aliases": [alias],
        "accent_type": accent_type,
        "preview_accents": ["flat"],
        "word_type": "PROPER_NOUN",
        "priority": 5,
        "status": "confirmed",
    }


def _write_dictionary(path: Path, entries: list[dict[str, object]]) -> None:
    path.write_text(
        json.dumps({"version": 1, "entries": entries}, ensure_ascii=False),
        encoding="utf-8",
    )


class DictionaryLayerTests(unittest.TestCase):
    def _project(
        self,
        root: Path,
        common: Path,
        discipline: tuple[Path, ...],
        lecture: tuple[Path, ...],
    ) -> ProjectConfig:
        return ProjectConfig(
            root=root,
            config_path=root / "config.toml",
            input_dir=root / "Input",
            output_dir=root / "Output",
            work_dir=root / "Work",
            common_dictionary=common,
            discipline_dictionaries=discipline,
            lecture_dictionaries=lecture,
            target_minutes=0,
        )

    def test_later_dictionary_layer_overrides_same_id(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            common = root / "common.json"
            discipline = root / "discipline.json"
            lecture = root / "lecture.json"
            _write_dictionary(
                common,
                [_entry("alan-turing", "アランチューリング", "あらんちゅーりんぐ")],
            )
            _write_dictionary(
                discipline,
                [_entry("alan-turing", "アランチューリング", "あらん・ちゅーりんぐ", 1)],
            )
            _write_dictionary(lecture, [_entry("lecture-term", "コウギ", "こうぎ")])
            dictionary = load_dictionary_layers(
                self._project(root, common, (discipline,), (lecture,))
            )

        self.assertEqual(len(dictionary.entries), 2)
        self.assertEqual(
            dictionary.replace_aliases("あらん・ちゅーりんぐ"),
            "アランチューリング",
        )
        self.assertEqual(
            dictionary.replace_aliases("あらんちゅーりんぐ"),
            "あらんちゅーりんぐ",
        )
        self.assertEqual(dictionary.entries[0].accent_type, 1)

    def test_conflicting_alias_between_different_ids_is_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            common = root / "common.json"
            discipline = root / "discipline.json"
            _write_dictionary(
                common,
                [_entry("first", "ダイイチ", "きょうつう")],
            )
            _write_dictionary(
                discipline,
                [_entry("second", "ダイニ", "きょうつう")],
            )

            with self.assertRaisesRegex(ValueError, "alias"):
                load_dictionary_layers(
                    self._project(root, common, (discipline,), ())
                )


if __name__ == "__main__":
    unittest.main()
