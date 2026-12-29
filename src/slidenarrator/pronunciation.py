from __future__ import annotations

import argparse
import json
import re
from dataclasses import dataclass, replace
from datetime import datetime
from pathlib import Path
from typing import Any
from uuid import uuid4

import requests

from .core import Settings, VoicevoxClient, load_settings, project_root

WORD_TYPES = {"PROPER_NOUN", "COMMON_NOUN", "VERB", "ADJECTIVE", "SUFFIX"}
PREVIEW_ACCENTS = {"flat", "head", "tail"}
HEX_TO_KATAKANA = "アイウエオカキクケコサシスセソタ"
SMALL_KANA = "ァィゥェォャュョヮ"


@dataclass(frozen=True)
class AccentPhrase:
    surface: str
    pronunciation: str
    accent_type: int


@dataclass(frozen=True)
class PronunciationEntry:
    id: str
    surface: str
    pronunciation: str
    aliases: tuple[str, ...]
    accent_type: int | None
    preview_accents: tuple[str, ...]
    word_type: str
    priority: int
    status: str = "provisional"
    accent_phrases: tuple[AccentPhrase, ...] = ()


@dataclass(frozen=True)
class PronunciationDictionary:
    entries: tuple[PronunciationEntry, ...]

    @property
    def active_entries(self) -> tuple[PronunciationEntry, ...]:
        return tuple(
            entry
            for entry in self.entries
            if (
                all(part.accent_type >= 0 for part in entry.accent_phrases)
                if entry.accent_phrases
                else entry.accent_type is not None
            )
        )

    @property
    def unconfirmed_entries(self) -> tuple[PronunciationEntry, ...]:
        active_ids = {entry.id for entry in self.active_entries}
        return tuple(entry for entry in self.entries if entry.id not in active_ids)

    def relevant_entries(self, text: str) -> tuple[PronunciationEntry, ...]:
        return tuple(
            entry
            for entry in self.active_entries
            if (
                entry.surface in text
                or any(alias in text for alias in entry.aliases)
                or any(part.surface in text for part in entry.accent_phrases)
            )
        )

    def replace_aliases(self, text: str) -> str:
        replacements: dict[str, str] = {}
        for entry in self.active_entries:
            target = (
                " ".join(part.surface for part in entry.accent_phrases)
                if entry.accent_phrases
                else entry.surface
            )
            for alias in entry.aliases:
                replacements[alias] = target
            if entry.accent_phrases:
                replacements[entry.surface] = target
        if not replacements:
            return text
        pattern = re.compile(
            "|".join(re.escape(alias) for alias in sorted(replacements, key=len, reverse=True))
        )
        return pattern.sub(lambda match: replacements[match.group()], text)


def count_moras(pronunciation: str) -> int:
    return sum(character not in SMALL_KANA for character in pronunciation)


def load_pronunciation_dictionary(path: Path) -> PronunciationDictionary:
    with path.open(encoding="utf-8") as dictionary_file:
        document = json.load(dictionary_file)
    if (
        not isinstance(document, dict)
        or type(document.get("version")) is not int
        or document.get("version") != 1
    ):
        raise ValueError("発音辞書はversion 1のJSONオブジェクトである必要があります。")
    raw_entries = document.get("entries")
    if not isinstance(raw_entries, list) or not raw_entries:
        raise ValueError("発音辞書entriesには1件以上の項目が必要です。")

    entries: list[PronunciationEntry] = []
    seen_ids: set[str] = set()
    seen_surfaces: set[str] = set()
    seen_aliases: set[str] = set()
    for index, raw in enumerate(raw_entries, 1):
        if not isinstance(raw, dict):
            raise ValueError(f"発音辞書entries[{index}]はオブジェクトである必要があります。")
        entry_id = raw.get("id")
        surface = raw.get("surface")
        pronunciation = raw.get("pronunciation")
        aliases = raw.get("aliases")
        accent_type = raw.get("accent_type")
        preview_accents = raw.get("preview_accents")
        word_type = raw.get("word_type", "PROPER_NOUN")
        priority = raw.get("priority", 5)
        status = raw.get("status", "provisional")
        raw_accent_phrases = raw.get("accent_phrases", [])

        if not isinstance(entry_id, str) or not entry_id.strip():
            raise ValueError(f"発音辞書entries[{index}].idを指定してください。")
        if entry_id in seen_ids:
            raise ValueError(f"発音辞書のidが重複しています: {entry_id}")
        if not isinstance(surface, str) or not re.fullmatch(r"[ァ-ヶー]+", surface):
            raise ValueError(f"{entry_id}: surfaceは記号なしのカタカナで指定してください。")
        if surface in seen_surfaces:
            raise ValueError(f"発音辞書のsurfaceが重複しています: {surface}")
        if not isinstance(pronunciation, str) or not re.fullmatch(
            r"[ァ-ヶー]+", pronunciation
        ):
            raise ValueError(f"{entry_id}: pronunciationはカタカナで指定してください。")
        if not isinstance(aliases, list) or not aliases or not all(
            isinstance(alias, str) and alias for alias in aliases
        ):
            raise ValueError(f"{entry_id}: aliasesには1件以上の文字列が必要です。")
        if not isinstance(preview_accents, list) or not preview_accents or not all(
            isinstance(accent, str) and accent in PREVIEW_ACCENTS
            for accent in preview_accents
        ):
            raise ValueError(
                f"{entry_id}: preview_accentsにはflat, head, tailを指定してください。"
            )
        if accent_type is not None and (
            isinstance(accent_type, bool)
            or not isinstance(accent_type, int)
            or accent_type < 0
        ):
            raise ValueError(f"{entry_id}: accent_typeは0以上の整数またはnullです。")
        if accent_type is not None and accent_type > count_moras(pronunciation):
            raise ValueError(
                f"{entry_id}: accent_typeは読みのモーラ数以下で指定してください。"
            )
        if not isinstance(raw_accent_phrases, list):
            raise ValueError(f"{entry_id}: accent_phrasesは配列で指定してください。")
        accent_phrases: list[AccentPhrase] = []
        for part_index, raw_part in enumerate(raw_accent_phrases, 1):
            if not isinstance(raw_part, dict):
                raise ValueError(
                    f"{entry_id}: accent_phrases[{part_index}]はオブジェクトが必要です。"
                )
            part_surface = raw_part.get("surface")
            part_pronunciation = raw_part.get("pronunciation")
            part_accent = raw_part.get("accent_type")
            if not isinstance(part_surface, str) or not re.fullmatch(
                r"[ァ-ヶー]+", part_surface
            ):
                raise ValueError(
                    f"{entry_id}: accent_phrases[{part_index}].surfaceはカタカナで指定してください。"
                )
            if not isinstance(part_pronunciation, str) or not re.fullmatch(
                r"[ァ-ヶー]+", part_pronunciation
            ):
                raise ValueError(
                    f"{entry_id}: accent_phrases[{part_index}].pronunciationはカタカナで指定してください。"
                )
            if (
                isinstance(part_accent, bool)
                or not isinstance(part_accent, int)
                or part_accent < 0
                or part_accent > count_moras(part_pronunciation)
            ):
                raise ValueError(
                    f"{entry_id}: accent_phrases[{part_index}].accent_typeは読みのモーラ数以下の0以上の整数が必要です。"
                )
            accent_phrases.append(
                AccentPhrase(
                    surface=part_surface,
                    pronunciation=part_pronunciation,
                    accent_type=part_accent,
                )
            )
        if accent_phrases and (
            len(accent_phrases) < 2
            or "".join(part.surface for part in accent_phrases) != surface
            or "".join(part.pronunciation for part in accent_phrases) != pronunciation
        ):
            raise ValueError(
                f"{entry_id}: accent_phrases must contain at least two parts whose "
                "surface and reading concatenate to the entry."
            )
        if not isinstance(status, str) or status not in {"confirmed", "provisional"}:
            raise ValueError(
                f"{entry_id}: statusはconfirmedまたはprovisionalです。"
            )
        if status == "confirmed" and accent_type is None and not accent_phrases:
            raise ValueError(
                f"{entry_id}: confirmed項目にはaccent_typeが必要です。"
            )
        if not isinstance(word_type, str) or word_type not in WORD_TYPES:
            raise ValueError(f"{entry_id}: 未対応のword_typeです: {word_type!r}")
        if isinstance(priority, bool) or not isinstance(priority, int) or not 0 <= priority <= 10:
            raise ValueError(f"{entry_id}: priorityは0～10の整数です。")

        for alias in aliases:
            if alias in seen_aliases:
                raise ValueError(f"ひらがな別名が重複しています: {alias}")
            seen_aliases.add(alias)
        seen_ids.add(entry_id)
        seen_surfaces.add(surface)
        entries.append(
            PronunciationEntry(
                id=entry_id,
                surface=surface,
                pronunciation=pronunciation,
                aliases=tuple(aliases),
                accent_type=accent_type,
                preview_accents=tuple(dict.fromkeys(preview_accents)),
                word_type=word_type,
                priority=priority,
                status=status,
                accent_phrases=tuple(accent_phrases),
            )
        )
    return PronunciationDictionary(tuple(entries))


def sync_pronunciation_dictionary(
    pronunciation_dictionary: PronunciationDictionary,
    client: VoicevoxClient,
) -> tuple[int, int, int]:
    entries = pronunciation_dictionary.active_entries
    skipped = len(pronunciation_dictionary.unconfirmed_entries)
    if not entries:
        return 0, 0, skipped

    desired_words: dict[str, dict[str, Any]] = {}
    for entry in entries:
        words = (
            [
                {
                    "surface": part.surface,
                    "pronunciation": part.pronunciation,
                    "accent_type": part.accent_type,
                }
                for part in entry.accent_phrases
            ]
            if entry.accent_phrases
            else [
                {
                    "surface": entry.surface,
                    "pronunciation": entry.pronunciation,
                    "accent_type": entry.accent_type,
                }
            ]
        )
        for word in words:
            word["word_type"] = entry.word_type
            word["priority"] = entry.priority
            previous = desired_words.get(word["surface"])
            if previous is not None and previous != word:
                raise ValueError(
                    f"Pronunciation dictionary layers conflict for "
                    f"surface {word['surface']!r}."
                )
            desired_words[word["surface"]] = word

    existing_words = client.get_user_dict()
    pending: list[dict[str, Any]] = []
    unchanged = 0
    for desired in desired_words.values():
        matches = [
            existing
            for existing in existing_words.values()
            if existing.get("surface") == desired["surface"]
        ]
        if not matches:
            pending.append(desired)
            continue
        if any(
            match.get("pronunciation") != desired["pronunciation"]
            or match.get("accent_type") != desired["accent_type"]
            for match in matches
        ):
            raise ValueError(
                "VOICEVOXユーザー辞書に異なる設定のsurfaceがあります: "
                f"{desired['surface']}。"
                "既存項目を確認してから再実行してください。"
            )
        unchanged += 1

    added = 0
    for word in pending:
        client.add_user_dict_word(
            surface=word["surface"],
            pronunciation=word["pronunciation"],
            accent_type=word["accent_type"],
            word_type=word["word_type"],
            priority=word["priority"],
        )
        added += 1
    return added, unchanged, skipped


def _temporary_surface(existing_surfaces: set[str]) -> str:
    while True:
        suffix = "".join(HEX_TO_KATAKANA[int(char, 16)] for char in uuid4().hex)
        surface = f"プレビュー用語{suffix}"
        if surface not in existing_surfaces:
            return surface


def generate_pronunciation_previews(
    pronunciation_dictionary: PronunciationDictionary,
    client: VoicevoxClient,
    settings: Settings,
    output_dir: Path,
) -> list[dict[str, Any]]:
    if output_dir.exists():
        raise FileExistsError(f"試聴先がすでに存在します: {output_dir}")
    output_dir.mkdir(parents=True)
    original_user_dict = client.get_user_dict()
    existing_surfaces = {
        word.get("surface")
        for word in original_user_dict.values()
        if isinstance(word.get("surface"), str)
    }
    manifest: list[dict[str, Any]] = []

    for entry in pronunciation_dictionary.entries:
        temp_surface = _temporary_surface(existing_surfaces)
        existing_surfaces.add(temp_surface)
        word_uuid = client.add_user_dict_word(
            surface=temp_surface,
            pronunciation=entry.pronunciation,
            accent_type=0,
            word_type=entry.word_type,
            priority=10,
        )
        try:
            name_query = client.audio_query(temp_surface, settings)
            name_phrases = name_query.get("accent_phrases")
            if not isinstance(name_phrases, list) or len(name_phrases) != 1:
                raise ValueError(
                    f"{entry.id}: 試聴語が単一アクセント句として解析されませんでした。"
                )
            name_phrase = name_phrases[0]
            name_moras = (
                name_phrase.get("moras") if isinstance(name_phrase, dict) else None
            )
            if not isinstance(name_moras, list) or not name_moras:
                raise ValueError(f"{entry.id}: アクセント句のモーラを取得できません。")
            name_mora_count = len(name_moras)
            base_query = client.audio_query(temp_surface + "は。", settings)
            accent_phrases = base_query.get("accent_phrases")
            if not isinstance(accent_phrases, list) or len(accent_phrases) != 1:
                raise ValueError(
                    f"{entry.id}: 助詞「は」を含む試聴文が単一アクセント句として解析されませんでした。"
                )
            phrase = accent_phrases[0]
            phrase_moras = phrase.get("moras") if isinstance(phrase, dict) else None
            if not isinstance(phrase_moras, list) or len(phrase_moras) != name_mora_count + 1:
                raise ValueError(
                    f"{entry.id}: 試聴文のモーラ数が想定と一致しません。"
                )
            phrase_mora_count = len(phrase_moras)
            dictionary_accents = {
                "flat": 0,
                "head": 1,
                "tail": name_mora_count,
            }
            query_accents = {
                "flat": phrase_mora_count,
                "head": 1,
                "tail": name_mora_count,
            }
            for label in entry.preview_accents:
                accent_type = dictionary_accents[label]
                query = json.loads(json.dumps(base_query))
                query["accent_phrases"][0]["accent"] = query_accents[label]
                query["accent_phrases"] = client.mora_data(
                    query["accent_phrases"], settings
                )
                audio = client.synthesize_query(query, settings)
                filename = f"{entry.id}_accent-{accent_type:02d}.wav"
                (output_dir / filename).write_bytes(audio)
                manifest.append(
                    {
                        "id": entry.id,
                        "surface": entry.surface,
                        "pronunciation": entry.pronunciation,
                        "accent_type": accent_type,
                        "accent_label": label,
                        "mora_count": name_mora_count,
                        "file": filename,
                    }
                )
        finally:
            client.delete_user_dict_word(word_uuid)

    if client.get_user_dict() != original_user_dict:
        raise RuntimeError("試聴後のVOICEVOXユーザー辞書が元の状態に戻っていません。")
    (output_dir / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return manifest


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="発音辞書の試聴WAV生成とVOICEVOXユーザー辞書への登録を行います。"
    )
    subparsers = parser.add_subparsers(dest="command", required=True)
    for command, description in (
        ("preview", "アクセント候補の試聴WAVを生成"),
        ("sync", "設定済みの発音辞書をVOICEVOXへ登録"),
    ):
        command_parser = subparsers.add_parser(command, help=description)
        command_parser.add_argument(
            "--dictionary",
            type=Path,
            default=project_root() / "dictionaries" / "common.json",
            help="Git管理する発音辞書JSON",
        )
        command_parser.add_argument(
            "--config",
            type=Path,
            default=project_root() / "config.toml",
            help="VOICEVOX URLを含む設定TOML",
        )
        if command == "preview":
            command_parser.add_argument(
                "--output-dir",
                type=Path,
                help="試聴WAVの保存先（既存ディレクトリは上書きしません）",
            )
    return parser


def main(argv: list[str] | None = None) -> None:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        pronunciation_dictionary = load_pronunciation_dictionary(args.dictionary)
        settings = load_settings(args.config)
    except (OSError, json.JSONDecodeError, ValueError) as exc:
        parser.error(str(exc))

    with VoicevoxClient(settings.url) as client:
        try:
            if args.command == "sync":
                added, unchanged, skipped = sync_pronunciation_dictionary(
                    pronunciation_dictionary, client
                )
                print(
                    f"登録: {added}件 / 登録済み: {unchanged}件 / 未設定でスキップ: {skipped}件"
                )
                return

            output_dir = args.output_dir
            if output_dir is None:
                run_id = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
                output_dir = project_root() / "output" / "pronunciation-previews" / run_id
            manifest = generate_pronunciation_previews(
                pronunciation_dictionary,
                client,
                replace(settings, speaker=2),
                output_dir,
            )
        except (OSError, ValueError, requests.RequestException, RuntimeError) as exc:
            parser.error(f"発音辞書処理に失敗しました: {exc}")

    print(f"VOICEVOX 四国めたん（ノーマル、ID 2）")
    print(f"試聴WAV: {len(manifest)}件 / 保存先: {output_dir}")
    for item in manifest:
        print(
            f"{item['id']}: accent_type={item['accent_type']} "
            f"({item['accent_label']}) -> {output_dir / item['file']}"
        )


if __name__ == "__main__":
    main()
