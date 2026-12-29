from __future__ import annotations

import argparse
import math
import shutil
import subprocess
import sys
import tempfile
import time
from dataclasses import replace
from pathlib import Path

import requests
from pptx import Presentation

from .core import (
    Settings,
    VoicevoxClient,
    add_voice_override_arguments,
    apply_voice_overrides,
    audio_directory_for,
    load_settings,
    parse_float_list,
    parse_integer_list,
    parse_page_selector,
    project_root,
    read_wav_duration,
    slide_audio_path,
)


def _play_file(path: Path) -> None:
    player = shutil.which("afplay")
    if player is None:
        raise RuntimeError("macOS標準のafplayが見つかりません。")
    subprocess.run([player, str(path)], check=True)


def _preview(
    text: str,
    speakers: list[int],
    speeds: list[float],
    client: VoicevoxClient,
    settings: Settings,
) -> None:
    if not text.strip():
        raise ValueError("--preview の文章が空です。")
    with tempfile.TemporaryDirectory(prefix="slidenarrator-preview-") as directory:
        temp_dir = Path(directory)
        for speaker in speakers:
            for speed in speeds:
                preview_settings = replace(settings, speaker=speaker, speed=speed)
                audio = client.synthesize(text, preview_settings)
                path = temp_dir / f"speaker_{speaker}_speed_{speed:g}.wav"
                path.write_bytes(audio)
                print(f"試聴: speaker={speaker}, speed={speed:g}", flush=True)
                _play_file(path)


def _print_audio_list(pages: list[int], audio_dir: Path) -> None:
    total = 0.0
    found = 0
    for page in pages:
        path = slide_audio_path(audio_dir, page)
        if not path.is_file():
            print(f"Slide {page:03d}: 音声なし")
            continue
        duration = read_wav_duration(path)
        total += duration
        found += 1
        print(f"Slide {page:03d}: {duration:.1f}秒")
    print(f"合計（音声のみ）: {total:.1f}秒 / {total / 60:.1f}分 ({found}ページ)")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="生成済みWAVの試聴・再生時間確認とVOICEVOXの読み上げ試聴を行います。"
    )
    parser.add_argument("pptx", nargs="?", type=Path, help="対象PowerPointファイル")
    parser.add_argument(
        "--config", type=Path, default=project_root() / "config.toml",
        help="設定TOMLファイル",
    )
    parser.add_argument("--pages", help="対象ページ。例: 3-7")
    parser.add_argument("--list", action="store_true", help="ページごとの音声時間を表示")
    parser.add_argument(
        "--audio-root", type=Path, help="audioディレクトリの親パス"
    )
    parser.add_argument(
        "--preview", "--preview-text", dest="preview", help="任意の文章を生成して試聴"
    )
    parser.add_argument("--speakers", help="試聴する話者ID。例: 2,29,30")
    parser.add_argument("--speeds", help="比較する速度。例: 0.9,1.0,1.1")
    parser.add_argument(
        "--list-speakers", action="store_true", help="VOICEVOXの話者・スタイル一覧を表示"
    )
    parser.add_argument("--slide-pause", type=float, help="ページ間の再生待機時間（秒）")
    add_voice_override_arguments(parser)
    return parser


def main(argv: list[str] | None = None) -> None:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        settings = apply_voice_overrides(load_settings(args.config), args)
        if args.slide_pause is not None:
            settings = replace(settings, slide_pause=args.slide_pause)
        if not math.isfinite(settings.slide_pause) or settings.slide_pause < 0:
            raise ValueError("slide-pause は有限の0以上の数値で指定してください。")
    except (OSError, ValueError) as exc:
        parser.error(str(exc))

    if args.list_speakers and (
        args.preview is not None or args.list or args.pages is not None
    ):
        parser.error("--list-speakers は他の再生オプションと同時に指定できません。")
    if args.list and args.preview is not None:
        parser.error("--list と --preview は同時に指定できません。")
    if args.preview is not None and (
        args.pptx is not None or args.pages is not None
    ):
        parser.error("--preview はPPTXファイルや --pages と同時に指定できません。")
    if args.speakers and args.speaker is not None:
        parser.error("--speakers と --speaker は同時に指定できません。")
    if args.speeds and args.speed is not None:
        parser.error("--speeds と --speed は同時に指定できません。")
    if args.preview is None and (args.speakers or args.speeds):
        parser.error("--speakers と --speeds は --preview と併用してください。")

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

        if args.preview is not None:
            try:
                speakers = (
                    parse_integer_list(args.speakers)
                    if args.speakers
                    else [settings.speaker]
                )
                speeds = parse_float_list(args.speeds) if args.speeds else [settings.speed]
                _preview(args.preview, speakers, speeds, client, settings)
            except (
                ValueError,
                requests.RequestException,
                OSError,
                subprocess.CalledProcessError,
                RuntimeError,
            ) as exc:
                parser.error(f"試聴音声を生成できません: {exc}")
            return

        if args.pptx is None:
            parser.error("PPTXファイルを指定するか、--preview を指定してください。")
        if not args.pptx.is_file():
            parser.error(f"PPTXファイルが見つかりません: {args.pptx}")
        presentation = Presentation(args.pptx)
        page_count = len(presentation.slides)
        try:
            pages = (
                parse_page_selector(args.pages, page_count)
                if args.pages is not None
                else list(range(1, page_count + 1))
            )
        except ValueError as exc:
            parser.error(str(exc))
        audio_dir = audio_directory_for(args.pptx, args.audio_root)

        if args.list:
            try:
                _print_audio_list(pages, audio_dir)
            except (OSError, ValueError) as exc:
                parser.error(f"WAVの再生時間を読み取れません: {exc}")
            return

        missing = [
            slide_audio_path(audio_dir, page)
            for page in pages
            if not slide_audio_path(audio_dir, page).is_file()
        ]
        if missing:
            parser.error("音声ファイルがありません: " + ", ".join(str(path) for path in missing))
        try:
            for index, page in enumerate(pages):
                path = slide_audio_path(audio_dir, page)
                print(f"再生: Slide {page:03d}", flush=True)
                _play_file(path)
                if index + 1 < len(pages) and settings.slide_pause:
                    time.sleep(settings.slide_pause)
        except (OSError, subprocess.CalledProcessError, RuntimeError) as exc:
            print(f"音声を再生できません: {exc}", file=sys.stderr)
            raise SystemExit(1) from exc


if __name__ == "__main__":
    main()
