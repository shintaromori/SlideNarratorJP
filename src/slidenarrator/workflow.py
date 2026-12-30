from __future__ import annotations

import json
import math
import re
import shutil
from dataclasses import asdict, dataclass, replace
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from zipfile import ZipFile

import requests
from lxml import etree
from pptx import Presentation

from .analysis import (
    analyze_presentation,
    canonical_hash,
    sha256_file,
    sha256_text,
    write_json,
)
from .core import (
    Settings,
    estimate_japanese_speech_duration,
    estimate_speech_duration,
    load_settings,
    parse_page_selector,
    read_wav_duration,
)
from .dictionary_layers import dictionary_paths_for_project, load_dictionary_layers
from .embed import (
    CONTENT_TYPES_NS,
    NS,
    P_NS,
    PRES_PROPS_CONTENT_TYPE,
    REL_AUDIO,
    SHAPE_NAME_PREFIX,
    VOICE_CREDIT_PREFIX,
    _presentation_properties_part,
    _read_presentation_properties,
    _relationships_part,
    _resolve_relationship_target,
    _slide_part_paths,
    embed_presentation,
)
from .markdown import (
    SlideSection,
    is_reading_script,
    parse_slide_markdown,
    render_slide_markdown,
    validate_slide_sections,
)
from .project import (
    ProjectConfig,
    ReadingMode,
    load_project_config,
    resolve_input_file,
    work_slug,
)
from .tts import (
    MixedSpeechEngine,
    VoicevoxEngine,
    create_english_engine,
    has_english_segment,
    remove_english_segments,
)

_UNCONVERTED_READING = re.compile(
    r"[一-龯々〆ヵヶA-Za-zＡ-Ｚａ-ｚ0-9０-９"
    r"Α-Ωα-ω=<>≤≥≠±×÷∑∫√∞^_⁰¹²³⁴⁵⁶⁷⁸⁹₀₁₂₃₄₅₆₇₈₉]"
)
_UNRESOLVED_JAPANESE_NOTATION = re.compile(
    r"[Α-Ωα-ω=<>≤≥≠±×÷∑∫√∞^_⁰¹²³⁴⁵⁶⁷⁸⁹₀₁₂₃₄₅₆₇₈₉]"
)


@dataclass(frozen=True)
class LectureStatus:
    input_path: Path
    work_dir: Path
    analysis: dict[str, Any]
    state: dict[str, Any]
    narration: dict[int, SlideSection]
    reading: dict[int, SlideSection]
    reading_mode: ReadingMode
    speech_overrides: dict[int, SlideSection]
    settings: Settings
    dictionary: Any
    report: dict[str, Any]


def _new_state() -> dict[str, Any]:
    return {
        "schema_version": 1,
        "source_slides": {},
        "approved_scripts": {},
        "kana_sources": {},
        "speech_sources": {},
        "audio": {},
        "audio_modes": {"japanese": {}, "kana": {}},
        "latest_output": None,
    }


def _load_state(work_dir: Path) -> dict[str, Any]:
    path = work_dir / "state.json"
    if not path.is_file():
        return _new_state()
    with path.open(encoding="utf-8") as state_file:
        state = json.load(state_file)
    if not isinstance(state, dict) or state.get("schema_version") != 1:
        raise ValueError(f"Unsupported SlideNarrator state file: {path}")
    for key in ("source_slides", "approved_scripts", "kana_sources", "audio"):
        if not isinstance(state.get(key), dict):
            raise ValueError(f"Invalid {key!r} data in {path}")
    state.setdefault("speech_sources", {})
    if not isinstance(state["speech_sources"], dict):
        raise ValueError(f"Invalid 'speech_sources' data in {path}")
    if "audio_modes" not in state:
        state["audio_modes"] = {"japanese": {}, "kana": dict(state["audio"])}
    modes = state["audio_modes"]
    if not isinstance(modes, dict) or any(
        not isinstance(modes.get(mode), dict) for mode in ("japanese", "kana")
    ):
        raise ValueError(f"Invalid 'audio_modes' data in {path}")
    state.setdefault("latest_output", None)
    return state


def _save_state(work_dir: Path, state: dict[str, Any]) -> None:
    write_json(work_dir / "state.json", state)


def _load_analysis(work_dir: Path) -> dict[str, Any]:
    path = work_dir / "analysis.json"
    if not path.is_file():
        raise FileNotFoundError(
            f"No slide analysis found in {work_dir}; run 'slidenarrator analyze' first."
        )
    with path.open(encoding="utf-8") as analysis_file:
        analysis = json.load(analysis_file)
    if (
        not isinstance(analysis, dict)
        or analysis.get("schema_version") != 1
        or not isinstance(analysis.get("slides"), list)
    ):
        raise ValueError(f"Invalid SlideNarrator analysis file: {path}")
    return analysis


def _read_sections(
    work_dir: Path, page_count: int, *, read_kana: bool = True
) -> tuple[dict[int, SlideSection], dict[int, SlideSection]]:
    narration_path = work_dir / "narration.md"
    reading_path = work_dir / "narration_kana.md"
    if not narration_path.is_file():
        raise FileNotFoundError(f"Japanese narration file not found: {narration_path}")
    narration = parse_slide_markdown(
        narration_path.read_text(encoding="utf-8"), label=str(narration_path)
    )
    validate_slide_sections(narration, page_count, label=str(narration_path))
    if read_kana and reading_path.exists():
        if not reading_path.is_file():
            raise ValueError(f"Kana narration is not a file: {reading_path}")
        reading = parse_slide_markdown(
            reading_path.read_text(encoding="utf-8"), label=str(reading_path)
        )
        validate_slide_sections(reading, page_count, label=str(reading_path))
    else:
        reading = {
            page: SlideSection(page, section.title, "")
            for page, section in narration.items()
        }
    return narration, reading


def _read_speech_overrides(
    work_dir: Path, page_count: int
) -> dict[int, SlideSection]:
    path = work_dir / "narration_speech.md"
    if not path.exists():
        return {}
    if not path.is_file():
        raise ValueError(f"Speech narration is not a file: {path}")
    sections = parse_slide_markdown(path.read_text(encoding="utf-8"), label=str(path))
    extra = sorted(set(sections) - set(range(1, page_count + 1)))
    if extra:
        raise ValueError(
            f"{path} contains out-of-range slides: {', '.join(map(str, extra))}"
        )
    return {page: section for page, section in sections.items() if section.body}


def _create_markdown_files(
    work_dir: Path,
    analysis: dict[str, Any],
) -> tuple[bool, dict[int, str]]:
    narration_path = work_dir / "narration.md"
    reading_path = work_dir / "narration_kana.md"
    narration_created = not narration_path.exists()
    if narration_created:
        narration_content = render_slide_markdown(
            analysis["document_title"],
            [
                (slide["page"], slide["title"], slide["notes"])
                for slide in analysis["slides"]
            ],
        )
        with narration_path.open("x", encoding="utf-8") as narration_file:
            narration_file.write(narration_content)

    narration_sections = parse_slide_markdown(
        narration_path.read_text(encoding="utf-8"), label=str(narration_path)
    )
    validate_slide_sections(
        narration_sections, analysis["slide_count"], label=str(narration_path)
    )

    seeded_readings: dict[int, str] = {}
    if not reading_path.exists():
        reading_slides: list[tuple[int, str, str]] = []
        for slide in analysis["slides"]:
            page = slide["page"]
            notes = slide["notes"]
            seed = (
                notes
                if slide["notes_kind"] == "reading"
                and narration_sections[page].body == notes.strip()
                else ""
            )
            reading_slides.append((page, slide["title"], seed))
            if seed:
                seeded_readings[page] = seed
        reading_content = render_slide_markdown(
            analysis["document_title"], reading_slides
        )
        with reading_path.open("x", encoding="utf-8") as reading_file:
            reading_file.write(reading_content)
    return narration_created, seeded_readings


def analyze_lecture(
    input_path: Path | None = None,
    *,
    config: ProjectConfig | None = None,
    target_minutes: float | None = None,
) -> tuple[Path, dict[str, Any]]:
    project = config or load_project_config()
    source = resolve_input_file(project, input_path)
    work_dir = project.work_dir / work_slug(source)
    work_dir.mkdir(parents=True, exist_ok=True)

    analysis = analyze_presentation(source, work_dir)
    duration_target = project.target_minutes if target_minutes is None else target_minutes
    if (
        isinstance(duration_target, bool)
        or not isinstance(duration_target, (int, float))
        or not math.isfinite(duration_target)
        or duration_target < 0
    ):
        raise ValueError("target_minutes must be a finite number zero or greater.")

    analysis["work_directory"] = str(work_dir)
    analysis["narration_markdown"] = "narration.md"
    analysis["reading_mode"] = project.reading_mode
    analysis["reading_markdown"] = (
        "narration_kana.md" if project.reading_mode == "kana" else "narration.md"
    )
    analysis["speech_corrections_markdown"] = "narration_speech.md"
    analysis["target_minutes"] = float(duration_target)

    _, seeded_readings = _create_markdown_files(work_dir, analysis)
    narration, reading = _read_sections(
        work_dir,
        analysis["slide_count"],
        read_kana=project.reading_mode == "kana" or bool(seeded_readings),
    )
    state = _load_state(work_dir)
    for slide in analysis["slides"]:
        page_key = str(slide["page"])
        state["source_slides"].setdefault(
            page_key,
            {
                "fingerprint": slide["fingerprint"],
                "notes_sha256": slide["notes_sha256"],
            },
        )
        if slide["page"] in seeded_readings:
            state["kana_sources"].setdefault(
                page_key,
                {
                    "japanese_sha256": sha256_text(narration[slide["page"]].body),
                    "kana_sha256": sha256_text(reading[slide["page"]].body),
                },
            )

    write_json(work_dir / "analysis.json", analysis)
    _save_state(work_dir, state)
    return work_dir, analysis


def _audio_settings(settings: Settings) -> dict[str, Any]:
    return {
        "url": settings.url,
        "speaker": settings.speaker,
        "speed": settings.speed,
        "pitch": settings.pitch,
        "intonation": settings.intonation,
        "volume": settings.volume,
        "sentence_pause": settings.sentence_pause,
        "paragraph_pause": settings.paragraph_pause,
    }


def _dictionary_signature(dictionary: Any, text: str) -> list[dict[str, Any]]:
    entries = []
    for entry in dictionary.relevant_entries(text):
        entries.append(
            {
                "id": entry.id,
                "surface": entry.surface,
                "pronunciation": entry.pronunciation,
                "aliases": list(entry.aliases),
                "accent_type": entry.accent_type,
                "accent_phrases": [
                    asdict(phrase) for phrase in entry.accent_phrases
                ],
                "word_type": entry.word_type,
                "priority": entry.priority,
            }
        )
    return entries


def _audio_fingerprint(
    *,
    slide: dict[str, Any],
    japanese_text: str,
    reading_text: str,
    settings: Settings,
    dictionary: Any,
    reading_mode: ReadingMode,
    legacy: bool = False,
) -> str:
    dictionary_entries = _dictionary_signature(dictionary, reading_text)
    settings_signature = _audio_settings(settings)
    if has_english_segment(reading_text):
        settings_signature["english_tts"] = {
            "engine": settings.english_engine,
            "voice": settings.english_voice,
            "segment_pause": settings.english_segment_pause,
        }
    payload = {
        "source_slide": slide["fingerprint"],
        "japanese_script": sha256_text(japanese_text),
        "reading_script": dictionary.replace_aliases(reading_text),
        "dictionary": dictionary_entries,
        "settings": settings_signature,
    }
    if not legacy:
        payload["reading_mode"] = reading_mode
    elif reading_mode != "kana":
        raise ValueError("Legacy audio fingerprints are only valid for kana mode.")
    return canonical_hash(payload)


def audio_root_for_mode(work_dir: Path, reading_mode: ReadingMode) -> Path:
    root = work_dir / "audio"
    return root / "japanese" if reading_mode == "japanese" else root


def _active_audio_dir(
    work_dir: Path, input_path: Path, reading_mode: ReadingMode
) -> Path:
    return audio_root_for_mode(work_dir, reading_mode) / input_path.stem


def _pages_from_option(selector: str | None, page_count: int) -> list[int]:
    if selector is None:
        return list(range(1, page_count + 1))
    return parse_page_selector(selector, page_count)


def get_lecture_status(
    input_path: Path | None = None,
    *,
    config: ProjectConfig | None = None,
    settings: Settings | None = None,
) -> LectureStatus:
    project = config or load_project_config()
    source = resolve_input_file(project, input_path)
    work_dir = project.work_dir / work_slug(source)
    analysis = _load_analysis(work_dir)
    if Path(analysis["input"]["path"]).resolve() != source.resolve():
        raise ValueError(f"Analysis in {work_dir} belongs to a different input PPTX.")

    narration, kana = _read_sections(
        work_dir,
        analysis["slide_count"],
        read_kana=project.reading_mode == "kana",
    )
    speech_overrides = (
        _read_speech_overrides(work_dir, analysis["slide_count"])
        if project.reading_mode == "japanese"
        else {}
    )
    reading = (
        {
            page: speech_overrides.get(page, section)
            for page, section in narration.items()
        }
        if project.reading_mode == "japanese"
        else kana
    )
    state = _load_state(work_dir)
    voice_settings = settings or load_settings(project.config_path)
    dictionary = load_dictionary_layers(project)
    input_changed = sha256_file(source) != analysis["input"]["sha256"]
    report: dict[str, Any] = {
        "input_changed_since_analysis": input_changed,
        "missing_japanese": [],
        "script_review_required": [],
        "source_changed": [],
        "missing_reading": [],
        "reading_review": [],
        "stale_reading": [],
        "missing_audio": [],
        "stale_audio": [],
        "current_audio": [],
        "animation_slides": [
            slide["page"] for slide in analysis["slides"] if slide["animations"]
        ],
    }
    audio_dir = _active_audio_dir(work_dir, source, project.reading_mode)

    for slide in analysis["slides"]:
        page = slide["page"]
        page_key = str(page)
        japanese_text = narration[page].body
        reading_text = reading[page].body
        source_snapshot = state["source_slides"].get(page_key)
        source_changed = (
            source_snapshot is None
            or source_snapshot.get("fingerprint") != slide["fingerprint"]
            or source_snapshot.get("notes_sha256") != slide["notes_sha256"]
        )
        if source_changed:
            report["source_changed"].append(page)

        japanese_hash = sha256_text(japanese_text)
        reading_hash = sha256_text(reading_text)
        if not japanese_text:
            report["missing_japanese"].append(page)
        if project.reading_mode == "kana" and not reading_text:
            report["missing_reading"].append(page)
        elif reading_text and (
            _UNCONVERTED_READING
            if project.reading_mode == "kana"
            else _UNRESOLVED_JAPANESE_NOTATION
        ).search(remove_english_segments(reading_text)):
            report["reading_review"].append(page)

        approval = state["approved_scripts"].get(page_key)
        approval_current = (
            isinstance(approval, dict)
            and approval.get("japanese_sha256") == japanese_hash
            and approval.get("fingerprint") == slide["fingerprint"]
            and approval.get("notes_sha256") == slide["notes_sha256"]
        )
        review_required = (
            not slide["notes"]
            or source_changed
            or (
                project.reading_mode == "japanese"
                and japanese_text != slide["notes"].strip()
            )
        )
        if japanese_text and review_required and not approval_current:
            report["script_review_required"].append(page)

        if project.reading_mode == "kana":
            kana_source = state["kana_sources"].get(page_key)
            kana_current = (
                isinstance(kana_source, dict)
                and kana_source.get("japanese_sha256") == japanese_hash
                and kana_source.get("kana_sha256") == reading_hash
            )
            if reading_text and not kana_current:
                report["stale_reading"].append(page)
        elif page in speech_overrides:
            speech_source = state["speech_sources"].get(page_key)
            speech_current = (
                isinstance(speech_source, dict)
                and speech_source.get("japanese_sha256") == japanese_hash
                and speech_source.get("speech_sha256") == reading_hash
            )
            if not speech_current:
                report["stale_reading"].append(page)

        if not japanese_text or not reading_text:
            continue
        fingerprint = _audio_fingerprint(
            slide=slide,
            japanese_text=japanese_text,
            reading_text=reading_text,
            settings=voice_settings,
            dictionary=dictionary,
            reading_mode=project.reading_mode,
        )
        active_path = audio_dir / f"slide_{page:03d}.wav"
        audio_state = state["audio_modes"][project.reading_mode].get(page_key)
        accepted_fingerprints = {fingerprint}
        if project.reading_mode == "kana":
            accepted_fingerprints.add(
                _audio_fingerprint(
                    slide=slide,
                    japanese_text=japanese_text,
                    reading_text=reading_text,
                    settings=voice_settings,
                    dictionary=dictionary,
                    reading_mode="kana",
                    legacy=True,
                )
            )
        if not active_path.is_file():
            report["missing_audio"].append(page)
        elif (
            isinstance(audio_state, dict)
            and audio_state.get("fingerprint") in accepted_fingerprints
            and audio_state.get("sha256") == sha256_file(active_path)
        ):
            read_wav_duration(active_path)
            report["current_audio"].append(page)
        else:
            report["stale_audio"].append(page)

    estimate = (
        estimate_japanese_speech_duration
        if project.reading_mode == "japanese"
        else estimate_speech_duration
    )
    duration_estimates = {
        slide["page"]: estimate(
            reading[slide["page"]].body,
            speed=voice_settings.speed,
            sentence_pause=voice_settings.sentence_pause,
            paragraph_pause=voice_settings.paragraph_pause,
        )
        for slide in analysis["slides"]
    }
    report["estimated_duration_seconds"] = {
        "minimum": sum(value[0] for value in duration_estimates.values()),
        "maximum": sum(value[1] for value in duration_estimates.values()),
        "by_slide": {
            str(page): {"minimum": value[0], "maximum": value[1]}
            for page, value in duration_estimates.items()
        },
    }
    target_minutes = analysis.get("target_minutes", 0)
    report["duration_target_minutes"] = target_minutes
    report["duration_target_exceeded"] = (
        target_minutes > 0
        and report["estimated_duration_seconds"]["maximum"] > target_minutes * 60
    )

    return LectureStatus(
        input_path=source,
        work_dir=work_dir,
        analysis=analysis,
        state=state,
        narration=narration,
        reading=reading,
        reading_mode=project.reading_mode,
        speech_overrides=speech_overrides,
        settings=voice_settings,
        dictionary=dictionary,
        report=report,
    )


def approve_scripts(
    pages: str,
    input_path: Path | None = None,
    *,
    config: ProjectConfig | None = None,
) -> list[int]:
    status = get_lecture_status(input_path, config=config)
    if status.report["input_changed_since_analysis"]:
        raise ValueError("Run 'slidenarrator analyze' before approving changed slides.")
    selected_pages = _pages_from_option(pages, status.analysis["slide_count"])
    for page in selected_pages:
        section = status.narration[page]
        if not section.body:
            raise ValueError(f"Slide {page} has no Japanese narration to approve.")
        slide = status.analysis["slides"][page - 1]
        page_key = str(page)
        status.state["approved_scripts"][page_key] = {
            "japanese_sha256": sha256_text(section.body),
            "fingerprint": slide["fingerprint"],
            "notes_sha256": slide["notes_sha256"],
            "approved_at": datetime.now(timezone.utc).isoformat(),
        }
        status.state["source_slides"][page_key] = {
            "fingerprint": slide["fingerprint"],
            "notes_sha256": slide["notes_sha256"],
        }
    _save_state(status.work_dir, status.state)
    return selected_pages


def mark_readings_current(
    pages: str,
    input_path: Path | None = None,
    *,
    config: ProjectConfig | None = None,
) -> list[int]:
    project = config or load_project_config()
    status = get_lecture_status(input_path, config=replace(project, reading_mode="kana"))
    if status.report["input_changed_since_analysis"]:
        raise ValueError("Run 'slidenarrator analyze' before marking kana narration current.")
    selected_pages = _pages_from_option(pages, status.analysis["slide_count"])
    for page in selected_pages:
        japanese_text = status.narration[page].body
        reading_text = status.reading[page].body
        if not japanese_text or not reading_text:
            raise ValueError(
                f"Slide {page} must have both Japanese and kana narration first."
            )
        status.state["kana_sources"][str(page)] = {
            "japanese_sha256": sha256_text(japanese_text),
            "kana_sha256": sha256_text(reading_text),
            "marked_at": datetime.now(timezone.utc).isoformat(),
        }
    _save_state(status.work_dir, status.state)
    return selected_pages


def mark_speech_current(
    pages: str,
    input_path: Path | None = None,
    *,
    config: ProjectConfig | None = None,
) -> list[int]:
    project = config or load_project_config()
    status = get_lecture_status(
        input_path, config=replace(project, reading_mode="japanese")
    )
    if status.report["input_changed_since_analysis"]:
        raise ValueError("Run 'slidenarrator analyze' before marking speech current.")
    selected_pages = _pages_from_option(pages, status.analysis["slide_count"])
    for page in selected_pages:
        japanese_text = status.narration[page].body
        override = status.speech_overrides.get(page)
        if not japanese_text or override is None:
            raise ValueError(
                f"Slide {page} must have Japanese narration and a speech correction."
            )
        status.state["speech_sources"][str(page)] = {
            "japanese_sha256": sha256_text(japanese_text),
            "speech_sha256": sha256_text(override.body),
            "marked_at": datetime.now(timezone.utc).isoformat(),
        }
    _save_state(status.work_dir, status.state)
    return selected_pages


def _preflight_pages(status: LectureStatus, pages: list[int]) -> None:
    blockers: list[str] = []
    checks = [
        ("Japanese narration missing", "missing_japanese"),
        ("teacher review required", "script_review_required"),
        ("reading narration missing", "missing_reading"),
        ("reading narration out of date", "stale_reading"),
    ]
    if status.reading_mode == "japanese":
        checks.append(("speech notation requires correction", "reading_review"))
    for label, key in checks:
        affected = sorted(set(pages) & set(status.report[key]))
        if affected:
            blockers.append(f"{label}: {', '.join(map(str, affected))}")
    if status.report["input_changed_since_analysis"]:
        blockers.append("input PPTX changed; run 'slidenarrator analyze' again")
    if blockers:
        raise ValueError("Cannot synthesize audio: " + "; ".join(blockers))


def _write_generation_snapshot(
    status: LectureStatus,
    project: ProjectConfig,
    speaker_name: str | None = None,
    style_name: str | None = None,
) -> None:
    snapshot_path = status.work_dir / "generation_config.json"
    if speaker_name is None and snapshot_path.is_file():
        existing_snapshot = json.loads(snapshot_path.read_text(encoding="utf-8"))
        existing_voice = existing_snapshot.get("voice", {})
        if (
            isinstance(existing_voice, dict)
            and existing_voice.get("speaker") == status.settings.speaker
        ):
            speaker_name = existing_snapshot.get("speaker_name")
            style_name = existing_snapshot.get("style_name")
    write_json(
        snapshot_path,
        {
            "input": status.analysis["input"],
            "voice": asdict(status.settings),
            "speaker_name": speaker_name,
            "style_name": style_name,
            "dictionary_layers": [
                str(path) for path in dictionary_paths_for_project(project)
            ],
            "dictionary_sha256": canonical_hash(
                [
                    asdict(entry)
                    for entry in status.dictionary.entries
                ]
            ),
            "reading_mode": status.reading_mode,
            "target_minutes": status.analysis.get("target_minutes", 0),
        },
    )


def _write_generation_manifest(status: LectureStatus, *, reused: dict[int, bool]) -> None:
    slides: dict[str, Any] = {}
    audio_dir = _active_audio_dir(
        status.work_dir, status.input_path, status.reading_mode
    )
    for slide in status.analysis["slides"]:
        page = slide["page"]
        page_key = str(page)
        audio_state = status.state["audio_modes"][status.reading_mode].get(page_key)
        audio_path = audio_dir / f"slide_{page:03d}.wav"
        if not isinstance(audio_state, dict) or not audio_path.is_file():
            slides[page_key] = {"status": "pending"}
            continue
        slides[page_key] = {
            "status": (
                "current"
                if page in status.report["current_audio"] or reused.get(page)
                else "stale"
                if page in status.report["stale_audio"]
                else "generated"
            ),
            "audio_path": str(audio_path.relative_to(status.work_dir)),
            "duration_seconds": audio_state["duration_seconds"],
            "sha256": audio_state["sha256"],
            "fingerprint": audio_state["fingerprint"],
            "japanese_sha256": sha256_text(status.narration[page].body),
            "reading_sha256": sha256_text(status.reading[page].body),
            "source_slide_sha256": slide["fingerprint"],
            "reused": reused.get(page, False),
        }
    write_json(
        status.work_dir / "manifest.json",
        {
            "schema_version": 1,
            "updated_at": datetime.now(timezone.utc).isoformat(),
            "input": status.analysis["input"],
            "work_directory": str(status.work_dir),
            "output": status.state.get("latest_output"),
            "settings": asdict(status.settings),
            "reading_mode": status.reading_mode,
            "slides": slides,
        },
    )


def synthesize_audio(
    input_path: Path | None = None,
    *,
    pages: str | None = None,
    config: ProjectConfig | None = None,
    settings: Settings | None = None,
) -> dict[str, Any]:
    project = config or load_project_config()
    status = get_lecture_status(input_path, config=project, settings=settings)
    selected_pages = _pages_from_option(pages, status.analysis["slide_count"])
    _preflight_pages(status, selected_pages)
    _write_generation_snapshot(status, project)
    audio_records = status.state["audio_modes"][status.reading_mode]

    if all(page in status.report["current_audio"] for page in selected_pages):
        reused = {
            page: {
                "duration_seconds": audio_records[str(page)]["duration_seconds"],
                "sha256": audio_records[str(page)]["sha256"],
                "fingerprint": audio_records[str(page)]["fingerprint"],
                "reused": True,
            }
            for page in selected_pages
        }
        for page in selected_pages:
            print(f"Slide {page:03d}: {reused[page]['duration_seconds']:.1f}s (reused)")
        _write_generation_manifest(
            status,
            reused={page: True for page in selected_pages},
        )
        return {
            "work_dir": status.work_dir,
            "generated": {str(page): item for page, item in reused.items()},
            "duration_seconds": sum(
                item["duration_seconds"] for item in reused.values()
            ),
        }

    unconfirmed = status.dictionary.unconfirmed_entries
    if unconfirmed:
        print(
            "Warning: pronunciation entries without accent_type are skipped: "
            + ", ".join(entry.id for entry in unconfirmed)
        )
    with VoicevoxEngine(status.settings) as engine:
        speaker_name, style_name = engine.validate_style()
        _write_generation_snapshot(
            status, project, speaker_name=speaker_name, style_name=style_name
        )
        added, unchanged, skipped = engine.sync_pronunciations(status.dictionary)
        print(
            f"Pronunciation dictionary: {added} added, {unchanged} unchanged, "
            f"{skipped} without accent_type skipped"
        )

        audio_dir = _active_audio_dir(
            status.work_dir, status.input_path, status.reading_mode
        )
        audio_dir.mkdir(parents=True, exist_ok=True)
        version_root = status.work_dir / "audio" / "versions"
        reused: dict[int, bool] = {}
        generated: dict[str, Any] = {}
        mixed_engine: MixedSpeechEngine | None = None
        for page in selected_pages:
            page_key = str(page)
            if page in status.report["current_audio"]:
                record = audio_records[page_key]
                reused[page] = True
                generated[page_key] = {
                    "duration_seconds": record["duration_seconds"],
                    "sha256": record["sha256"],
                    "fingerprint": record["fingerprint"],
                    "reused": True,
                }
                print(f"Slide {page:03d}: {record['duration_seconds']:.1f}s (reused)")
                continue
            slide = status.analysis["slides"][page - 1]
            japanese_text = status.narration[page].body
            reading_text = status.reading[page].body
            fingerprint = _audio_fingerprint(
                slide=slide,
                japanese_text=japanese_text,
                reading_text=reading_text,
                settings=status.settings,
                dictionary=status.dictionary,
                reading_mode=status.reading_mode,
            )
            version_path = (
                version_root
                / f"slide_{page:03d}"
                / f"{fingerprint}.wav"
            )
            if status.reading_mode == "kana" and not version_path.is_file():
                legacy_fingerprint = _audio_fingerprint(
                    slide=slide,
                    japanese_text=japanese_text,
                    reading_text=reading_text,
                    settings=status.settings,
                    dictionary=status.dictionary,
                    reading_mode="kana",
                    legacy=True,
                )
                legacy_path = version_root / f"slide_{page:03d}" / f"{legacy_fingerprint}.wav"
                previous = audio_records.get(page_key)
                if (
                    legacy_path.is_file()
                    and isinstance(previous, dict)
                    and previous.get("fingerprint") == legacy_fingerprint
                    and previous.get("sha256") == sha256_file(legacy_path)
                ):
                    fingerprint = legacy_fingerprint
                    version_path = legacy_path
            if version_path.is_file():
                previous = audio_records.get(page_key)
                if (
                    isinstance(previous, dict)
                    and previous.get("fingerprint") == fingerprint
                    and previous.get("sha256") != sha256_file(version_path)
                ):
                    raise ValueError(f"Cached WAV is corrupt on slide {page}.")
                duration = read_wav_duration(version_path)
                reused[page] = True
            else:
                effective_text = status.dictionary.replace_aliases(reading_text)
                if has_english_segment(effective_text):
                    if mixed_engine is None:
                        mixed_engine = MixedSpeechEngine(
                            engine,
                            create_english_engine(status.settings),
                            status.settings,
                        )
                    duration = mixed_engine.synthesize_slide(
                        effective_text, version_path
                    )
                else:
                    duration = engine.synthesize_slide(effective_text, version_path)
                reused[page] = False

            active_path = audio_dir / f"slide_{page:03d}.wav"
            shutil.copyfile(version_path, active_path)
            audio_hash = sha256_file(active_path)
            record = {
                "fingerprint": fingerprint,
                "sha256": audio_hash,
                "duration_seconds": duration,
                "version_path": str(version_path.relative_to(status.work_dir)),
                "reading_mode": status.reading_mode,
                "generated_at": datetime.now(timezone.utc).isoformat(),
            }
            audio_records[page_key] = record
            status.state["audio"][page_key] = record
            if page not in status.report["current_audio"]:
                status.state["latest_output"] = None
            _save_state(status.work_dir, status.state)
            generated[page_key] = {
                "duration_seconds": duration,
                "sha256": audio_hash,
                "fingerprint": fingerprint,
                "reused": reused[page],
            }
            print(
                f"Slide {page:03d}: {duration:.1f}s "
                f"({'reused' if reused[page] else 'generated'})"
            )

    refreshed_status = get_lecture_status(
        status.input_path, config=project, settings=status.settings
    )
    _write_generation_manifest(refreshed_status, reused=reused)
    return {
        "work_dir": status.work_dir,
        "generated": generated,
        "duration_seconds": sum(
            item["duration_seconds"] for item in generated.values()
        ),
    }


def _notes_ready_copy(
    input_path: Path,
    work_dir: Path,
    source_sha256: str,
    narration: dict[int, SlideSection],
) -> Path:
    narration_hash = canonical_hash(
        {str(page): section.body for page, section in narration.items()}
    )
    staging_dir = work_dir / "staging"
    staging_dir.mkdir(parents=True, exist_ok=True)
    staged_path = staging_dir / f"notes_{source_sha256[:12]}_{narration_hash[:12]}.pptx"
    if not staged_path.is_file():
        presentation = Presentation(input_path)
        for page, slide in enumerate(presentation.slides, 1):
            notes_frame = slide.notes_slide.notes_text_frame
            if notes_frame is None:
                raise ValueError(f"Slide {page} has no editable speaker notes frame.")
            notes_frame.text = narration[page].body
        presentation.save(staged_path)

    staged_presentation = Presentation(staged_path)
    if len(staged_presentation.slides) != len(narration):
        raise ValueError("Notes staging PPTX has a different slide count.")
    for page, slide in enumerate(staged_presentation.slides, 1):
        actual = slide.notes_slide.notes_text_frame
        if actual is None or actual.text.strip() != narration[page].body.strip():
            raise ValueError(f"Speaker notes staging failed on slide {page}.")
    return staged_path


def _validate_embedded_output(
    *,
    original_path: Path,
    output_path: Path,
    audio_dir: Path,
    narration: dict[int, SlideSection],
    analysis: dict[str, Any],
    slide_pause: float,
    voice_credit: str,
) -> dict[str, Any]:
    if sha256_file(original_path) != analysis["input"]["sha256"]:
        raise ValueError("The original input PPTX changed during generation.")
    with ZipFile(output_path) as archive:
        corrupt_member = archive.testzip()
        if corrupt_member is not None:
            raise ValueError(f"Output PPTX contains a corrupt member: {corrupt_member}")
        slide_parts = _slide_part_paths(archive)
        if len(slide_parts) != analysis["slide_count"]:
            raise ValueError("Output slide count differs from the analyzed input.")
        content_types = etree.fromstring(archive.read("[Content_Types].xml"))
        wav_types = [
            item.get("ContentType")
            for item in content_types.findall(f"{{{CONTENT_TYPES_NS}}}Default")
            if item.get("Extension", "").casefold() == "wav"
        ]
        if wav_types != ["audio/x-wav"]:
            raise ValueError("Output PPTX does not declare WAV as audio/x-wav.")

        properties_part = _presentation_properties_part(archive)
        if properties_part is None:
            raise ValueError("Output PPTX has no presentation properties.")
        property_types = [
            item.get("ContentType")
            for item in content_types.findall(f"{{{CONTENT_TYPES_NS}}}Override")
            if item.get("PartName") == f"/{properties_part}"
        ]
        if property_types != [PRES_PROPS_CONTENT_TYPE]:
            raise ValueError("Output PPTX has an invalid presentation properties content type.")
        properties = _read_presentation_properties(archive, properties_part)
        show_properties = properties.findall(f"{{{P_NS}}}showPr")
        if (
            len(show_properties) != 1
            or any(
                show_properties[0].get(attribute) not in {"1", "true"}
                for attribute in ("useTimings", "showNarration")
            )
        ):
            raise ValueError("Output PPTX must enable slide timings and narration.")

        for page, slide_part in enumerate(slide_parts, 1):
            slide_root = etree.fromstring(archive.read(slide_part))
            if page == 1:
                cover_credits = [
                    "".join(shape.xpath(".//a:t/text()", namespaces=NS)).strip()
                    for shape in slide_root.xpath(
                        ".//p:sp[.//a:t]", namespaces=NS
                    )
                    if "".join(
                        shape.xpath(".//a:t/text()", namespaces=NS)
                    ).strip().startswith(VOICE_CREDIT_PREFIX)
                ]
                if cover_credits != [voice_credit]:
                    raise ValueError(
                        "Output cover does not contain exactly the expected VOICEVOX credit."
                    )
            audio_shapes = slide_root.xpath(
                ".//p:pic[p:nvPicPr/p:cNvPr[starts-with(@name, $prefix)]]",
                namespaces={"p": P_NS},
                prefix=SHAPE_NAME_PREFIX,
            )
            if len(audio_shapes) != 1:
                raise ValueError(f"Slide {page} must contain one SlideNarrator audio shape.")
            shape_id = audio_shapes[0].xpath(
                "./p:nvPicPr/p:cNvPr/@id", namespaces={"p": P_NS}
            )[0]
            audio_nodes = slide_root.xpath(
                ".//p:audio[.//p:spTgt[@spid=$shape_id]]",
                namespaces={"p": P_NS},
                shape_id=shape_id,
            )
            if len(audio_nodes) != 1:
                raise ValueError(f"Slide {page} audio playback timing is missing.")
            if audio_nodes[0].find(f"{{{P_NS}}}srcMedia") is not None:
                raise ValueError(f"Slide {page} uses an external audio source.")
            play_commands = slide_root.xpath(
                ".//p:cmd[@cmd='playFrom(0.0)'][.//p:spTgt[@spid=$shape_id]]",
                namespaces={"p": P_NS},
                shape_id=shape_id,
            )
            if not play_commands:
                raise ValueError(f"Slide {page} has no playFrom(0.0) audio command.")
            media_nodes = audio_nodes[0].xpath(
                "./p:cMediaNode", namespaces={"p": P_NS}
            )
            media_time_node = (
                media_nodes[0].find(f"{{{P_NS}}}cTn")
                if len(media_nodes) == 1
                else None
            )
            if (
                len(media_nodes) != 1
                or media_nodes[0].get("showWhenStopped") != "0"
                or media_time_node is None
                or media_time_node.get("display") != "0"
            ):
                raise ValueError(f"Slide {page} audio icon is not hidden.")

            audio_file_ids = audio_shapes[0].xpath(
                ".//a:audioFile/@r:link", namespaces=NS
            )
            if len(audio_file_ids) != 1:
                raise ValueError(f"Slide {page} has no embedded WAV relationship.")
            rels_part = _relationships_part(slide_part)
            relationships = etree.fromstring(archive.read(rels_part))
            audio_relationship = next(
                (
                    relationship
                    for relationship in relationships
                    if relationship.get("Id") == audio_file_ids[0]
                    and relationship.get("Type") == REL_AUDIO
                ),
                None,
            )
            if audio_relationship is None:
                raise ValueError(f"Slide {page} audio relationship is missing.")
            audio_part = _resolve_relationship_target(
                slide_part, audio_relationship.get("Target", "")
            )
            wav_path = audio_dir / f"slide_{page:03d}.wav"
            if archive.read(audio_part) != wav_path.read_bytes():
                raise ValueError(f"Slide {page} embedded WAV differs from its Work WAV.")

            duration = read_wav_duration(wav_path)
            expected_transition = str(round((duration + slide_pause) * 1000))
            transitions = list(slide_root.iter(f"{{{P_NS}}}transition"))
            if not transitions or any(
                transition.get("advClick") != "1"
                or transition.get("advTm") != expected_transition
                for transition in transitions
            ):
                raise ValueError(
                    f"Slide {page} transition does not match WAV duration plus slide pause."
                )

    output_presentation = Presentation(output_path)
    if len(output_presentation.slides) != len(narration):
        raise ValueError("Output PPTX slide count differs from narration.md.")
    for page, slide in enumerate(output_presentation.slides, 1):
        notes_frame = slide.notes_slide.notes_text_frame
        if notes_frame is None or notes_frame.text.strip() != narration[page].body.strip():
            raise ValueError(
                f"Slide {page} speaker notes do not match narration.md."
            )

    from .analysis import _slide_animations

    output_animations = _slide_animations(output_path, len(narration))
    input_animations = [slide["animations"] for slide in analysis["slides"]]
    if output_animations != input_animations:
        raise ValueError("Slide animations changed in the generated PowerPoint.")
    return {
        "slide_count": len(narration),
        "wav_count": len(narration),
        "sha256": sha256_file(output_path),
    }


def _output_path(
    project: ProjectConfig,
    input_path: Path,
    requested: Path | None,
) -> Path:
    if requested is not None:
        output = requested.expanduser()
        if not output.is_absolute():
            output = project.root / output
        output = output.resolve()
        if output.exists():
            raise FileExistsError(f"Refusing to overwrite existing output: {output}")
        return output

    project.output_dir.mkdir(parents=True, exist_ok=True)
    output = project.output_dir / f"{input_path.stem}_音声付き.pptx"
    if not output.exists():
        return output
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = project.output_dir / f"{input_path.stem}_音声付き_{timestamp}.pptx"
    suffix = 2
    while candidate.exists():
        candidate = project.output_dir / (
            f"{input_path.stem}_音声付き_{timestamp}_{suffix}.pptx"
        )
        suffix += 1
    return candidate


def embed_lecture(
    input_path: Path | None = None,
    *,
    output_path: Path | None = None,
    config: ProjectConfig | None = None,
    settings: Settings | None = None,
) -> dict[str, Any]:
    project = config or load_project_config()
    status = get_lecture_status(input_path, config=project, settings=settings)
    all_pages = list(range(1, status.analysis["slide_count"] + 1))
    _preflight_pages(status, all_pages)
    if status.report["missing_audio"] or status.report["stale_audio"]:
        missing = sorted(
            set(status.report["missing_audio"]) | set(status.report["stale_audio"])
        )
        raise ValueError(
            "Audio is missing or out of date on slides "
            + ", ".join(map(str, missing))
            + "; run 'slidenarrator synthesize' first."
        )

    staged_path = _notes_ready_copy(
        status.input_path,
        status.work_dir,
        status.analysis["input"]["sha256"],
        status.narration,
    )
    destination = _output_path(project, status.input_path, output_path)
    audio_dir = _active_audio_dir(
        status.work_dir, status.input_path, status.reading_mode
    )
    snapshot_path = status.work_dir / "generation_config.json"
    snapshot = (
        json.loads(snapshot_path.read_text(encoding="utf-8"))
        if snapshot_path.is_file()
        else {}
    )
    speaker_name = snapshot.get("speaker_name")
    snapshot_voice = snapshot.get("voice", {})
    if (
        not isinstance(speaker_name, str)
        or not speaker_name.strip()
        or not isinstance(snapshot_voice, dict)
        or snapshot_voice.get("speaker") != status.settings.speaker
    ):
        with VoicevoxEngine(status.settings) as engine:
            speaker_name, _ = engine.validate_style()
    voice_credit = f"{VOICE_CREDIT_PREFIX}{speaker_name}"
    timings = embed_presentation(
        staged_path,
        audio_dir,
        destination,
        status.settings.slide_pause,
        voice_credit,
    )
    validation = _validate_embedded_output(
        original_path=status.input_path,
        output_path=destination,
        audio_dir=audio_dir,
        narration=status.narration,
        analysis=status.analysis,
        slide_pause=status.settings.slide_pause,
        voice_credit=voice_credit,
    )

    status.state["latest_output"] = {
        "path": str(destination),
        "sha256": validation["sha256"],
        "created_at": datetime.now(timezone.utc).isoformat(),
    }
    _save_state(status.work_dir, status.state)
    _write_generation_manifest(status, reused={})
    animation_slides = status.report["animation_slides"]
    return {
        "input": status.input_path,
        "output": destination,
        "work_dir": status.work_dir,
        "timings": timings,
        "validation": validation,
        "animation_slides": animation_slides,
    }
