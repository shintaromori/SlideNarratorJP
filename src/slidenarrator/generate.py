from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path
from typing import Sequence

import requests
from pptx import Presentation

from .core import (
    Settings,
    VoicevoxClient,
    add_voice_override_arguments,
    apply_voice_overrides,
    audio_directory_for,
    get_notes_text,
    load_settings,
    parse_page_selector,
    project_root,
    render_slide,
    slide_audio_path,
)
from .pronunciation import (
    PronunciationDictionary,
    load_pronunciation_dictionary,
    sync_pronunciation_dictionary,
)


def generate_pages(
    presentation: Presentation,
    pages: Sequence[int],
    audio_dir: Path,
    client: VoicevoxClient,
    settings: Settings,
    *,
    overwrite: bool = False,
    pronunciation_dictionary: PronunciationDictionary | None = None,
) -> None:
    page_count = len(presentation.slides)
    if any(page < 1 or page > page_count for page in pages):
        raise ValueError(f"ページ番号は1～{page_count}の範囲で指定してください。")
    audio_dir.mkdir(parents=True, exist_ok=True)

    for page in pages:
        text = get_notes_text(presentation.slides[page - 1])
        if not text:
            print(f"Slide {page:03d}: ノートに台本がないためスキップ")
            continue
        if pronunciation_dictionary is not None:
            text = pronunciation_dictionary.replace_aliases(text)

        output_path = slide_audio_path(audio_dir, page)
        if output_path.exists() and not overwrite:
            print(f"Slide {page:03d}: 生成済みのためスキップ")
            continue

        print(f"Slide {page:03d}: {len(text)}文字", flush=True)
        started = time.perf_counter()
        duration = render_slide(text, output_path, client, settings)
        elapsed = time.perf_counter() - started
        print(f"  音声: {duration:.1f}秒 / 生成時間: {elapsed:.1f}秒", flush=True)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="PowerPointのノート欄からVOICEVOX音声を生成します。"
    )
    parser.add_argument("pptx", nargs="?", type=Path, help="入力PowerPointファイル")
    parser.add_argument(
        "--config", type=Path, default=project_root() / "config.toml",
        help="設定TOMLファイル",
    )
    parser.add_argument("--pages", help="対象ページ。例: 3,5,10-12")
    parser.add_argument(
        "--limit", type=int, help="先頭Nページだけを処理（旧オプション）"
    )
    parser.add_argument("--overwrite", action="store_true", help="既存WAVを上書き")
    parser.add_argument("--audio-root", type=Path, help="audioディレクトリの親パス")
    pronunciation_group = parser.add_mutually_exclusive_group()
    pronunciation_group.add_argument(
        "--pronunciation-dictionary",
        type=Path,
        default=project_root() / "dictionaries" / "common.json",
        help="発音辞書JSON（既定: リポジトリの標準辞書）",
    )
    pronunciation_group.add_argument(
        "--no-pronunciation-dictionary",
        action="store_true",
        help="標準発音辞書を適用しない",
    )
    parser.add_argument(
        "--list-speakers", action="store_true", help="VOICEVOXの話者・スタイル一覧を表示"
    )
    add_voice_override_arguments(parser, include_pauses=True)
    return parser


def main(argv: list[str] | None = None) -> None:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        settings = apply_voice_overrides(load_settings(args.config), args)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))

    with VoicevoxClient(settings.url) as client:
        if args.list_speakers:
            try:
                speakers = client.get_speakers()
            except requests.RequestException as exc:
                parser.error(f"VOICEVOX APIに接続できません: {exc}")
            print("ID\t話者\tスタイル")
            for speaker in speakers:
                for style in speaker.get("styles", []):
                    print(f"{style['id']}\t{speaker['name']}\t{style['name']}")
            return

        if args.pptx is None:
            parser.error("PPTXファイルを指定してください。")
        if not args.pptx.is_file():
            parser.error(f"PPTXファイルが見つかりません: {args.pptx}")

        try:
            pronunciation_dictionary = (
                None
                if args.no_pronunciation_dictionary
                else load_pronunciation_dictionary(args.pronunciation_dictionary)
            )
        except (OSError, ValueError) as exc:
            parser.error(f"発音辞書を読み込めません: {exc}")

        if pronunciation_dictionary is not None:
            unconfirmed = pronunciation_dictionary.unconfirmed_entries
            if unconfirmed:
                print(
                    "警告: accent_type未設定の発音辞書項目を適用せず続行します: "
                    + ", ".join(entry.id for entry in unconfirmed),
                    file=sys.stderr,
                    flush=True,
                )

        presentation = Presentation(args.pptx)
        page_count = len(presentation.slides)
        if args.pages is not None and args.limit is not None:
            parser.error("--pages と --limit は同時に指定できません。")
        try:
            if args.pages is not None:
                pages = parse_page_selector(args.pages, page_count)
            elif args.limit is not None:
                if not 1 <= args.limit <= page_count:
                    raise ValueError(f"--limit は1～{page_count}の範囲で指定してください。")
                pages = list(range(1, args.limit + 1))
            else:
                pages = list(range(1, page_count + 1))
        except ValueError as exc:
            parser.error(str(exc))

        audio_dir = audio_directory_for(args.pptx, args.audio_root)
        try:
            if pronunciation_dictionary is not None:
                added, unchanged, skipped = sync_pronunciation_dictionary(
                    pronunciation_dictionary, client
                )
                print(
                    f"発音辞書: VOICEVOXへ{added}件登録、{unchanged}件は登録済み、"
                    f"{skipped}件は未設定のためスキップ",
                    flush=True,
                )
            generate_pages(
                presentation,
                pages,
                audio_dir,
                client,
                settings,
                overwrite=args.overwrite,
                pronunciation_dictionary=pronunciation_dictionary,
            )
        except requests.RequestException as exc:
            print(f"VOICEVOX APIエラー: {exc}", file=sys.stderr)
            raise SystemExit(1) from exc
        except ValueError as exc:
            print(f"発音辞書エラー: {exc}", file=sys.stderr)
            raise SystemExit(1) from exc
        print("音声生成完了")


if __name__ == "__main__":
    main()
