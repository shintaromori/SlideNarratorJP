from __future__ import annotations

import argparse
import sys
from dataclasses import replace
from datetime import datetime
from pathlib import Path

import requests

from .core import (
    VoicevoxClient,
    add_voice_override_arguments,
    apply_voice_overrides,
    load_settings,
    validate_settings,
)
from .dictionary_layers import load_dictionary_layers
from .play import main as play_main
from .project import (
    ProjectConfig,
    load_project_config,
    resolve_input_file,
    work_slug,
)
from .pronunciation import generate_pronunciation_previews, sync_pronunciation_dictionary
from .workflow import (
    analyze_lecture,
    approve_scripts,
    embed_lecture,
    get_lecture_status,
    mark_readings_current,
    synthesize_audio,
    LectureStatus,
)


def _add_project_arguments(parser: argparse.ArgumentParser) -> None:
    parser.add_argument(
        "--config",
        type=Path,
        default=Path(__file__).resolve().parents[2] / "config.toml",
        help="Project TOML configuration",
    )
    parser.add_argument("--pptx", type=Path, help="Input PPTX (default: sole file in Input/)")


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="slidenarrator",
        description="Copilot-assisted Japanese narration and audio PowerPoint production.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    analyze = subparsers.add_parser("analyze", help="Analyze slides and initialize Work Markdown")
    _add_project_arguments(analyze)
    analyze.add_argument(
        "--target-minutes",
        type=float,
        help="Optional lecture duration goal for Copilot script generation",
    )

    status = subparsers.add_parser("status", help="Show script, audio, and build status")
    _add_project_arguments(status)

    approve = subparsers.add_parser(
        "approve-scripts", help="Record teacher approval of Japanese narration pages"
    )
    _add_project_arguments(approve)
    approve.add_argument("--pages", required=True, help="Pages, e.g. 2,4-6")

    mark_kana = subparsers.add_parser(
        "mark-kana-current", help="Record that kana narration matches Japanese narration"
    )
    _add_project_arguments(mark_kana)
    mark_kana.add_argument("--pages", required=True, help="Pages, e.g. 2,4-6")

    synthesize = subparsers.add_parser(
        "synthesize", help="Generate or reuse per-slide VOICEVOX WAV files"
    )
    _add_project_arguments(synthesize)
    synthesize.add_argument("--pages", help="Limit generation to pages, e.g. 2,4-6")
    add_voice_override_arguments(synthesize, include_pauses=True)

    embed = subparsers.add_parser(
        "embed", help="Embed current WAVs and Japanese narration notes into a new PPTX"
    )
    _add_project_arguments(embed)
    embed.add_argument("--output", type=Path, help="Output PPTX path (must not already exist)")
    embed.add_argument("--slide-pause", type=float, help="Override the post-audio page pause")

    play = subparsers.add_parser("play", help="Play or list generated slide audio")
    _add_project_arguments(play)
    play.add_argument("--pages", help="Pages to play or list, e.g. 1,4-6")
    play.add_argument("--list", action="store_true", help="List per-slide and total duration")

    preview = subparsers.add_parser(
        "preview", help="Generate short accent preview WAVs for dictionary entries"
    )
    _add_project_arguments(preview)
    preview.add_argument("--output-dir", type=Path, help="Preview output directory")

    sync = subparsers.add_parser(
        "sync-dictionary", help="Sync configured pronunciation layers to VOICEVOX"
    )
    _add_project_arguments(sync)

    return parser


def _project(args: argparse.Namespace, parser: argparse.ArgumentParser) -> ProjectConfig:
    try:
        return load_project_config(args.config)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))


def _print_pages(label: str, pages: list[int]) -> None:
    if pages:
        print(f"{label}: " + ", ".join(map(str, pages)))


def _print_status(status: LectureStatus) -> None:
    report = status.report
    print(f"Input: {status.input_path}")
    print(f"Work: {status.work_dir}")
    print(f"Slides: {status.analysis['slide_count']}")
    if report["input_changed_since_analysis"]:
        print("Input PPTX changed; run 'slidenarrator analyze' before continuing.")
    _print_pages("Japanese narration missing", report["missing_japanese"])
    _print_pages("Teacher approval required", report["script_review_required"])
    _print_pages("Kana narration missing", report["missing_reading"])
    _print_pages(
        "Kana narration may contain unconverted symbols/terms",
        report["reading_review"],
    )
    _print_pages("Kana narration needs conversion/update", report["stale_reading"])
    _print_pages("WAV missing", report["missing_audio"])
    _print_pages("WAV needs regeneration", report["stale_audio"])
    if report["current_audio"]:
        print("WAV current: " + ", ".join(map(str, report["current_audio"])))
    estimate = report["estimated_duration_seconds"]
    if estimate["maximum"] > 0:
        print(
            "Estimated narration duration (kana count, before synthesis): "
            f"{estimate['minimum'] / 60:.1f}-{estimate['maximum'] / 60:.1f} min"
        )
    if report["duration_target_exceeded"]:
        print(
            "Warning: estimated narration exceeds the "
            f"{report['duration_target_minutes']:.1f}-minute target; "
            "review the script without weakening required explanations."
        )
    if report["animation_slides"]:
        print(
            "Warning: animations may delay or cut off narration on slides "
            + ", ".join(map(str, report["animation_slides"]))
            + "; v1 does not synchronize narration with animations."
        )
def _run(args: argparse.Namespace, parser: argparse.ArgumentParser) -> None:
    project = _project(args, parser)
    if args.command == "analyze":
        try:
            work_dir, analysis = analyze_lecture(
                args.pptx,
                config=project,
                target_minutes=args.target_minutes,
            )
        except (OSError, ValueError, RuntimeError) as exc:
            parser.error(str(exc))
        existing_scripts = sum(bool(slide["notes"]) for slide in analysis["slides"])
        print(f"Analyzed {analysis['slide_count']} slides.")
        print(f"Work: {work_dir}")
        print("Japanese source of truth: " + str(work_dir / "narration.md"))
        print("Kana source of truth: " + str(work_dir / "narration_kana.md"))
        print(f"Slides with source speaker notes: {existing_scripts}")
        missing_scripts = [
            str(slide["page"])
            for slide in analysis["slides"]
            if not slide["notes"]
        ]
        if missing_scripts:
            print("Japanese narration needed on slides: " + ", ".join(missing_scripts))
        animation_slides = [
            str(slide["page"])
            for slide in analysis["slides"]
            if slide["animations"]
        ]
        if animation_slides:
            print(
                "Warning: animations may delay or cut off narration on slides "
                + ", ".join(animation_slides)
                + "; v1 does not synchronize narration with animations."
            )
        image_warning_slides = [
            str(slide["page"])
            for slide in analysis["slides"]
            if any(
                image.get("status") == "unavailable"
                for shape in slide["shapes"]
                if (image := shape.get("image"))
            )
        ]
        if image_warning_slides:
            print(
                "Warning: image data unavailable for picture elements on slides "
                + ", ".join(image_warning_slides)
                + "; inspect those slides visually."
            )
        return

    if args.command == "status":
        try:
            status = get_lecture_status(args.pptx, config=project)
        except (OSError, ValueError) as exc:
            parser.error(str(exc))
        _print_status(status)
        return

    if args.command == "approve-scripts":
        try:
            pages = approve_scripts(args.pages, args.pptx, config=project)
        except (OSError, ValueError) as exc:
            parser.error(str(exc))
        print("Approved Japanese narration for slides: " + ", ".join(map(str, pages)))
        return

    if args.command == "mark-kana-current":
        try:
            pages = mark_readings_current(args.pages, args.pptx, config=project)
        except (OSError, ValueError) as exc:
            parser.error(str(exc))
        print("Marked kana narration current for slides: " + ", ".join(map(str, pages)))
        return

    if args.command == "synthesize":
        try:
            settings = apply_voice_overrides(
                load_settings(project.config_path),
                args,
            )
            result = synthesize_audio(
                args.pptx,
                pages=args.pages,
                config=project,
                settings=settings,
            )
            print(
                f"Selected WAV duration: {result['duration_seconds']:.1f}s "
                f"({result['duration_seconds'] / 60:.1f} min)"
            )
            _print_status(
                get_lecture_status(
                    args.pptx,
                    config=project,
                    settings=settings,
                )
            )
        except (OSError, ValueError, RuntimeError, requests.RequestException) as exc:
            parser.error(str(exc))
        return

    if args.command == "embed":
        try:
            settings = load_settings(project.config_path)
            if args.slide_pause is not None:
                settings = validate_settings(
                    replace(settings, slide_pause=args.slide_pause)
                )
            result = embed_lecture(
                args.pptx,
                output_path=args.output,
                config=project,
                settings=settings,
            )
        except (OSError, ValueError, RuntimeError) as exc:
            parser.error(str(exc))
        print(f"Output: {result['output']}")
        print(
            f"Validated {result['validation']['slide_count']} slides and "
            f"{result['validation']['wav_count']} embedded WAV files."
        )
        total_duration = sum(duration for _, duration, _ in result["timings"])
        print(
            f"Total WAV narration: {total_duration:.1f}s "
            f"({total_duration / 60:.1f} min)"
        )
        total_with_slide_pauses = sum(duration_ms for _, _, duration_ms in result["timings"])
        print(
            f"Total playback including slide pauses: "
            f"{total_with_slide_pauses / 1000:.1f}s "
            f"({total_with_slide_pauses / 60000:.1f} min)"
        )
        print(
            f"Voice settings: style ID {settings.speaker}, speed {settings.speed:g}, "
            f"pitch {settings.pitch:g}, intonation {settings.intonation:g}, "
            f"volume {settings.volume:g}, slide pause {settings.slide_pause:g}s"
        )
        if result["animation_slides"]:
            print(
                "Warning: animations may delay or cut off narration on slides "
                + ", ".join(map(str, result["animation_slides"]))
                + "; v1 does not synchronize narration with animations."
            )
        return

    if args.command == "play":
        if args.pptx is None:
            try:
                input_path = resolve_input_file(project, None)
            except (OSError, ValueError) as exc:
                parser.error(str(exc))
        else:
            try:
                input_path = resolve_input_file(project, args.pptx)
            except (OSError, ValueError) as exc:
                parser.error(str(exc))
        work_dir = project.work_dir / work_slug(input_path)
        play_args = [
            str(input_path),
            "--config",
            str(project.config_path),
            "--audio-root",
            str(work_dir / "audio"),
        ]
        if args.pages:
            play_args.extend(["--pages", args.pages])
        if args.list:
            play_args.append("--list")
        try:
            play_main(play_args)
        except SystemExit as exc:
            if exc.code:
                parser.error(f"Playback failed with exit status {exc.code}.")
        return

    if args.command in {"preview", "sync-dictionary"}:
        try:
            settings = load_settings(project.config_path)
            dictionary = load_dictionary_layers(project)
            with VoicevoxClient(settings.url) as client:
                if args.command == "sync-dictionary":
                    added, unchanged, skipped = sync_pronunciation_dictionary(
                        dictionary, client
                    )
                    print(
                        f"Dictionary sync: {added} added, {unchanged} unchanged, "
                        f"{skipped} without accent_type skipped."
                    )
                    return

                output_dir = args.output_dir
                if output_dir is None:
                    run_id = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
                    output_dir = (
                        project.work_dir / "pronunciation-previews" / run_id
                    )
                elif not output_dir.is_absolute():
                    output_dir = project.root / output_dir
                manifest = generate_pronunciation_previews(
                    dictionary,
                    client,
                    replace(settings, speaker=2),
                    output_dir,
                )
        except (OSError, ValueError, RuntimeError, requests.RequestException) as exc:
            parser.error(str(exc))
        print(f"Preview WAVs: {len(manifest)} entries in {output_dir}")
        return

    parser.error(f"Unknown command: {args.command}")


def main(argv: list[str] | None = None) -> None:
    parser = _build_parser()
    args = parser.parse_args(sys.argv[1:] if argv is None else argv)
    _run(args, parser)


if __name__ == "__main__":
    main()
