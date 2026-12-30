from __future__ import annotations

import hashlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
import wave
from dataclasses import replace
from pathlib import Path
from unittest.mock import MagicMock, patch

from PIL import Image
from pptx import Presentation

from slidenarrator.core import Settings
from slidenarrator.markdown import parse_slide_markdown, render_slide_markdown
from slidenarrator.project import ProjectConfig, load_project_config, work_slug
from slidenarrator.workflow import (
    _audio_fingerprint,
    analyze_lecture,
    approve_scripts,
    embed_lecture,
    get_lecture_status,
    mark_readings_current,
    mark_speech_current,
    synthesize_audio,
)


def _wav_bytes(duration: float, sample_rate: int = 8000) -> bytes:
    stream = io.BytesIO()
    with wave.open(stream, "wb") as audio:
        audio.setnchannels(1)
        audio.setsampwidth(2)
        audio.setframerate(sample_rate)
        audio.writeframes(b"\x00\x00" * round(duration * sample_rate))
    return stream.getvalue()


def _make_presentation(path: Path, notes: list[str]) -> Path:
    presentation = Presentation()
    for page, note in enumerate(notes, 1):
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        textbox = slide.shapes.add_textbox(0, 0, 1000000, 300000)
        textbox.text = f"Slide {page} content"
        if note:
            slide.notes_slide.notes_text_frame.text = note
    presentation.save(path)
    return path


class LectureWorkflowTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)
        self.input_dir = self.root / "Input"
        self.output_dir = self.root / "Output"
        self.work_dir = self.root / "Work"
        for directory in (self.input_dir, self.output_dir, self.work_dir):
            directory.mkdir()

        self.common_dictionary = (
            Path(__file__).parents[1] / "dictionaries" / "common.json"
        )
        self.config_path = self.root / "config.toml"
        self.config_path.write_text(
            f"""
[voicevox]
url = "http://127.0.0.1:50021"
speaker = 2
speed = 1.0
pitch = 0.0
intonation = 1.0
volume = 1.0

[timing]
sentence_pause = 0.0
paragraph_pause = 0.0
slide_pause = 0.25

[paths]
input = "{self.input_dir}"
output = "{self.output_dir}"
work = "{self.work_dir}"

[dictionaries]
common = "{self.common_dictionary}"
discipline = []
lecture = []

[workflow]
target_minutes = 0
reading_mode = "kana"
""".strip()
            + "\n",
            encoding="utf-8",
        )
        self.project = ProjectConfig(
            root=self.root,
            config_path=self.config_path,
            input_dir=self.input_dir,
            output_dir=self.output_dir,
            work_dir=self.work_dir,
            common_dictionary=self.common_dictionary,
            discipline_dictionaries=(),
            lecture_dictionaries=(),
            target_minutes=0.0,
        )

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def _analyze(self, pptx: Path) -> Path:
        work_dir, _ = analyze_lecture(pptx, config=self.project)
        return work_dir

    def _voice_engine(self) -> tuple[MagicMock, MagicMock]:
        factory = MagicMock()
        engine = factory.return_value.__enter__.return_value
        engine.validate_style.return_value = ("四国めたん", "ノーマル")
        engine.sync_pronunciations.return_value = (4, 0, 0)

        def fake_render(text: str, output_path: Path) -> float:
            output_path.parent.mkdir(parents=True, exist_ok=True)
            output_path.write_bytes(_wav_bytes(0.5))
            return 0.5

        engine.synthesize_slide.side_effect = fake_render
        return factory, engine

    def test_analysis_extracts_slide_content_without_pdf_renderer(self) -> None:
        pptx = self.input_dir / "lecture.pptx"
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        text = slide.shapes.add_textbox(914400, 457200, 1828800, 457200)
        text.text = "資料の本文"
        slide.notes_slide.notes_text_frame.text = "既存ノートです。"

        png = io.BytesIO()
        first_frame = Image.new("RGB", (2, 2), "red")
        first_frame.save(png, format="PNG")
        gif = io.BytesIO()
        first_frame.save(
            gif,
            format="GIF",
            save_all=True,
            append_images=[Image.new("RGB", (2, 2), "blue")],
            duration=100,
            loop=0,
        )
        slide.shapes.add_picture(io.BytesIO(png.getvalue()), 0, 0)
        slide.shapes.add_picture(io.BytesIO(gif.getvalue()), 0, 914400)
        presentation.save(pptx)
        original_hash = hashlib.sha256(pptx.read_bytes()).hexdigest()

        command = """
import importlib.abc
import sys
from unittest.mock import patch

class BlockPDFRenderer(importlib.abc.MetaPathFinder):
    def find_spec(self, fullname, path=None, target=None):
        if fullname == "pymupdf" or fullname.startswith("pymupdf."):
            raise ModuleNotFoundError("PyMuPDF is deliberately unavailable")
        return None

sys.meta_path.insert(0, BlockPDFRenderer())
with patch("shutil.which", side_effect=AssertionError("Unexpected renderer lookup")):
    from slidenarrator.cli import main
    main(["analyze", "--config", sys.argv[1], "--pptx", sys.argv[2]])
"""
        result = subprocess.run(
            [sys.executable, "-c", command, str(self.config_path), str(pptx)],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(result.returncode, 0, result.stderr)

        work_dir = self.work_dir / work_slug(pptx)
        analysis = json.loads((work_dir / "analysis.json").read_text(encoding="utf-8"))
        analyzed_slide = analysis["slides"][0]
        self.assertEqual(analyzed_slide["notes"], "既存ノートです。")
        text_shape = next(
            shape for shape in analyzed_slide["shapes"] if shape["text"] == text.text
        )
        self.assertEqual(
            (
                text_shape["left"],
                text_shape["top"],
                text_shape["width"],
                text_shape["height"],
            ),
            (914400, 457200, 1828800, 457200),
        )
        extracted = {
            image["content_type"]: (work_dir / image["path"]).read_bytes()
            for image in analyzed_slide["images"]
        }
        self.assertEqual(extracted["image/png"], png.getvalue())
        self.assertEqual(extracted["image/gif"], gif.getvalue())
        with Image.open(io.BytesIO(extracted["image/gif"])) as animated:
            self.assertEqual(animated.n_frames, 2)
        self.assertFalse((work_dir / "renders").exists())
        self.assertEqual(hashlib.sha256(pptx.read_bytes()).hexdigest(), original_hash)

    def test_analysis_extracts_notes_once_and_never_overwrites_markdown(self) -> None:
        pptx = _make_presentation(
            self.input_dir / "lecture.pptx",
            ["既存の日本語台本です。", "ひらがなのだいほんです。", ""],
        )

        work_dir = self._analyze(pptx)
        narration_path = work_dir / "narration.md"
        reading_path = work_dir / "narration_kana.md"
        narration = narration_path.read_text(encoding="utf-8")
        reading = reading_path.read_text(encoding="utf-8")

        self.assertIn("## Slide 1:", narration)
        self.assertIn("既存の日本語台本です。", narration)
        self.assertIn("## Slide 3:", narration)
        self.assertIn("ひらがなのだいほんです。", reading)
        self.assertNotIn("既存の日本語台本です。", reading)
        narration_sections = parse_slide_markdown(narration, label="narration")
        reading_sections = parse_slide_markdown(reading, label="kana")
        state_path = work_dir / "state.json"
        state = json.loads(state_path.read_text(encoding="utf-8"))
        state["kana_sources"]["2"] = {
            "japanese_sha256": hashlib.sha256(
                narration_sections[2].body.encode("utf-8")
            ).hexdigest(),
            "kana_sha256": hashlib.sha256(
                reading_sections[2].body.encode("utf-8")
            ).hexdigest(),
        }
        state_path.write_text(json.dumps(state), encoding="utf-8")
        self.assertEqual(
            get_lecture_status(pptx, config=self.project).report["stale_reading"],
            [2],
        )

        edited = narration.replace(
            "既存の日本語台本です。", "教員が修正した正本です。"
        )
        narration_path.write_text(edited, encoding="utf-8")
        self._analyze(pptx)

        self.assertEqual(narration_path.read_text(encoding="utf-8"), edited)

    def test_ai_created_script_requires_teacher_approval(self) -> None:
        pptx = _make_presentation(self.input_dir / "new-lecture.pptx", [""])
        work_dir = self._analyze(pptx)
        narration_path = work_dir / "narration.md"
        reading_path = work_dir / "narration_kana.md"
        narration_path.write_text(
            render_slide_markdown("new lecture", [(1, "Slide 1 content", "生成台本です。")]),
            encoding="utf-8",
        )
        reading_path.write_text(
            render_slide_markdown("new lecture", [(1, "Slide 1 content", "せいせいたいほんです。")]),
            encoding="utf-8",
        )
        mark_readings_current("1", pptx, config=self.project)

        self.assertEqual(
            get_lecture_status(pptx, config=self.project).report[
                "script_review_required"
            ],
            [1],
        )
        approve_scripts("1", pptx, config=self.project)
        self.assertEqual(
            get_lecture_status(pptx, config=self.project).report[
                "script_review_required"
            ],
            [],
        )

    def test_duration_estimate_flags_target_without_rewriting_scripts(self) -> None:
        pptx = _make_presentation(self.input_dir / "target.pptx", ["日本語の講義台本です。"])
        work_dir, _ = analyze_lecture(
            pptx,
            config=self.project,
            target_minutes=0.01,
        )
        narration_path = work_dir / "narration.md"
        reading_path = work_dir / "narration_kana.md"
        narration_before = narration_path.read_text(encoding="utf-8")
        reading_path.write_text(
            render_slide_markdown(
                "target",
                [(1, "Slide 1 content", "にほんごのこうぎだいほんです。")],
            ),
            encoding="utf-8",
        )
        mark_readings_current("1", pptx, config=self.project)

        report = get_lecture_status(pptx, config=self.project).report

        self.assertTrue(report["duration_target_exceeded"])
        self.assertLess(
            report["estimated_duration_seconds"]["minimum"],
            report["estimated_duration_seconds"]["maximum"],
        )
        self.assertEqual(narration_path.read_text(encoding="utf-8"), narration_before)

    def test_status_warns_about_math_notation_left_in_kana_script(self) -> None:
        pptx = _make_presentation(self.input_dir / "notation.pptx", ["日本語の講義台本です。"])
        work_dir = self._analyze(pptx)
        reading_path = work_dir / "narration_kana.md"
        reading_path.write_text(
            render_slide_markdown(
                "notation",
                [(1, "Slide 1 content", "ゆーえぬ = 1")],
            ),
            encoding="utf-8",
        )
        mark_readings_current("1", pptx, config=self.project)

        report = get_lecture_status(pptx, config=self.project).report

        self.assertEqual(report["reading_review"], [1])
        self.assertNotIn(1, report["stale_reading"])

    def test_changed_script_regenerates_only_its_wav_and_notes_are_embedded(self) -> None:
        pptx = _make_presentation(
            self.input_dir / "partial.pptx",
            ["一枚目の台本。", "二枚目の台本。"],
        )
        work_dir = self._analyze(pptx)
        reading_path = work_dir / "narration_kana.md"
        reading_sections = parse_slide_markdown(
            reading_path.read_text(encoding="utf-8"), label="kana"
        )
        reading_path.write_text(
            render_slide_markdown(
                "partial",
                [
                    (1, reading_sections[1].title, "いちまいめのだいほん。"),
                    (2, reading_sections[2].title, "にまいめのだいほん。"),
                ],
            ),
            encoding="utf-8",
        )
        mark_readings_current("1-2", pptx, config=self.project)

        settings = Settings(
            sentence_pause=0,
            paragraph_pause=0,
            slide_pause=0.25,
        )
        engine_factory = MagicMock()
        engine = engine_factory.return_value.__enter__.return_value
        engine.validate_style.return_value = ("四国めたん", "ノーマル")
        engine.sync_pronunciations.return_value = (4, 0, 0)

        def fake_render(
            text: str,
            output_path: Path,
        ) -> float:
            duration = 0.75 if "へんこう" in text else 0.5
            output_path.parent.mkdir(parents=True, exist_ok=True)
            output_path.write_bytes(_wav_bytes(duration))
            return duration

        engine.synthesize_slide.side_effect = fake_render
        with (
            patch("slidenarrator.workflow.VoicevoxEngine", engine_factory),
        ):
            synthesize_audio(pptx, config=self.project, settings=settings)
            audio_dir = work_dir / "audio" / "kana" / pptx.stem
            first_page_hash = (audio_dir / "slide_001.wav").read_bytes()
            second_page_hash = (audio_dir / "slide_002.wav").read_bytes()
            engine.synthesize_slide.reset_mock()

            with patch(
                "slidenarrator.workflow.VoicevoxEngine",
                side_effect=AssertionError("VOICEVOX is not needed for cached WAVs"),
            ):
                cached = synthesize_audio(
                    pptx,
                    config=self.project,
                    settings=settings,
                )
            self.assertTrue(
                all(item["reused"] for item in cached["generated"].values())
            )
            engine.synthesize_slide.assert_not_called()

            narration_path = work_dir / "narration.md"
            narration_sections = parse_slide_markdown(
                narration_path.read_text(encoding="utf-8"), label="narration"
            )
            narration_path.write_text(
                render_slide_markdown(
                    "partial",
                    [
                        (1, narration_sections[1].title, narration_sections[1].body),
                        (2, narration_sections[2].title, "二枚目の変更台本。"),
                    ],
                ),
                encoding="utf-8",
            )
            reading_sections = parse_slide_markdown(
                reading_path.read_text(encoding="utf-8"), label="kana"
            )
            reading_path.write_text(
                render_slide_markdown(
                    "partial",
                    [
                        (1, reading_sections[1].title, reading_sections[1].body),
                        (2, reading_sections[2].title, "にまいめのへんこうだいほん。"),
                    ],
                ),
                encoding="utf-8",
            )
            mark_readings_current("2", pptx, config=self.project)
            engine.synthesize_slide.reset_mock()

            regenerated = synthesize_audio(
                pptx,
                pages="2",
                config=self.project,
                settings=settings,
            )

            self.assertEqual(list(regenerated["generated"]), ["2"])
            self.assertEqual(engine.synthesize_slide.call_count, 1)
            self.assertEqual((audio_dir / "slide_001.wav").read_bytes(), first_page_hash)
            self.assertNotEqual(
                (audio_dir / "slide_002.wav").read_bytes(), second_page_hash
            )

            embedded = embed_lecture(
                pptx,
                config=self.project,
                settings=settings,
            )

        output_presentation = Presentation(embedded["output"])
        self.assertEqual(
            output_presentation.slides[1].notes_slide.notes_text_frame.text.strip(),
            "二枚目の変更台本。",
        )
        self.assertEqual(embedded["validation"]["wav_count"], 2)
        self.assertTrue(embedded["output"].is_file())
        self.assertEqual(
            Presentation(pptx).slides[0].notes_slide.notes_text_frame.text.strip(),
            "一枚目の台本。",
        )

    def test_japanese_mode_uses_approved_text_without_kana_file(self) -> None:
        project = replace(self.project, reading_mode="japanese")
        pptx = _make_presentation(
            self.input_dir / "japanese.pptx", ["日本語の文章を読みます。"]
        )
        work_dir, analysis = analyze_lecture(pptx, config=project)
        self.assertEqual(analysis["reading_mode"], "japanese")
        self.assertEqual(analysis["reading_markdown"], "narration.md")
        self.assertEqual(analysis["speech_corrections_markdown"], "narration_speech.md")
        approve_scripts("1", pptx, config=project)
        (work_dir / "narration_kana.md").unlink()
        source_hash = hashlib.sha256(pptx.read_bytes()).hexdigest()
        narration = (work_dir / "narration.md").read_text(encoding="utf-8")

        status = get_lecture_status(pptx, config=project)
        self.assertEqual(status.reading[1].body, "日本語の文章を読みます。")
        self.assertEqual(status.report["missing_reading"], [])
        self.assertGreater(status.report["estimated_duration_seconds"]["minimum"], 0)

        factory, engine = self._voice_engine()
        with patch("slidenarrator.workflow.VoicevoxEngine", factory):
            result = synthesize_audio(pptx, config=project)

        self.assertFalse(result["generated"]["1"]["reused"])
        self.assertEqual(engine.synthesize_slide.call_args.args[0], "日本語の文章を読みます。")
        self.assertTrue(
            (work_dir / "audio" / "japanese" / pptx.stem / "slide_001.wav").is_file()
        )
        self.assertEqual((work_dir / "narration.md").read_text(encoding="utf-8"), narration)
        self.assertEqual(hashlib.sha256(pptx.read_bytes()).hexdigest(), source_hash)

    def test_speech_corrections_are_current_and_notes_remain_japanese(self) -> None:
        project = replace(self.project, reading_mode="japanese")
        pptx = _make_presentation(
            self.input_dir / "corrections.pptx",
            ["集計行を確認します。", "二枚目の説明です。"],
        )
        work_dir, _ = analyze_lecture(pptx, config=project)
        approve_scripts("1-2", pptx, config=project)
        narration_path = work_dir / "narration.md"
        original_narration = narration_path.read_text(encoding="utf-8")
        (work_dir / "narration_speech.md").write_text(
            render_slide_markdown(
                "corrections", [(1, "Slide 1 content", "しゅうけいぎょうを確認します。")]
            ),
            encoding="utf-8",
        )

        self.assertEqual(get_lecture_status(pptx, config=project).report["stale_reading"], [1])
        with self.assertRaisesRegex(ValueError, "reading narration out of date: 1"):
            synthesize_audio(pptx, pages="1", config=project)
        mark_speech_current("1", pptx, config=project)
        status = get_lecture_status(pptx, config=project)
        self.assertEqual(status.reading[1].body, "しゅうけいぎょうを確認します。")
        self.assertEqual(status.reading[2].body, "二枚目の説明です。")
        self.assertEqual(status.report["stale_reading"], [])

        settings = Settings(sentence_pause=0, paragraph_pause=0, slide_pause=0.25)
        factory, engine = self._voice_engine()
        with patch("slidenarrator.workflow.VoicevoxEngine", factory):
            synthesize_audio(pptx, config=project, settings=settings)
            embedded = embed_lecture(pptx, config=project, settings=settings)
        self.assertEqual(
            [call.args[0] for call in engine.synthesize_slide.call_args_list],
            ["しゅうけいぎょうを確認します。", "二枚目の説明です。"],
        )
        self.assertEqual(
            Presentation(embedded["output"]).slides[0].notes_slide.notes_text_frame.text,
            "集計行を確認します。",
        )
        self.assertEqual(narration_path.read_text(encoding="utf-8"), original_narration)

        narration_path.write_text(
            original_narration.replace("集計行を確認します。", "集計行を再確認します。"),
            encoding="utf-8",
        )
        changed = get_lecture_status(pptx, config=project).report
        self.assertEqual(changed["stale_reading"], [1])
        self.assertEqual(changed["script_review_required"], [1])

    def test_case_b_regenerates_case_a_audio_and_preserves_canonical_notes(self) -> None:
        pptx = _make_presentation(
            self.input_dir / "case-cache.pptx", ["正本の文章です。"]
        )
        work_dir = self._analyze(pptx)
        approve_scripts("1", pptx, config=self.project)
        narration_path = work_dir / "narration.md"
        original_narration = narration_path.read_text(encoding="utf-8")
        legacy_audio_dir = work_dir / "audio" / pptx.stem
        legacy_audio_dir.mkdir(parents=True)
        legacy_audio = legacy_audio_dir / "slide_001.wav"
        legacy_audio_bytes = _wav_bytes(1.0)
        legacy_audio.write_bytes(legacy_audio_bytes)
        kana_path = work_dir / "narration_kana.md"
        title = parse_slide_markdown(original_narration, label="narration")[1].title
        settings = Settings(sentence_pause=0, paragraph_pause=0, slide_pause=0.25)
        factory, _ = self._voice_engine()

        kana_path.write_text(
            render_slide_markdown(
                "case cache",
                [(1, title, "せいほん の ぶんしょうです。")],
            ),
            encoding="utf-8",
        )
        mark_readings_current("1", pptx, config=self.project)
        with patch("slidenarrator.workflow.VoicevoxEngine", factory):
            case_a = synthesize_audio(pptx, config=self.project, settings=settings)

        case_a_fingerprint = case_a["generated"]["1"]["fingerprint"]
        case_a_version = (
            work_dir
            / "audio"
            / "versions"
            / "slide_001"
            / f"{case_a_fingerprint}.wav"
        )
        case_a_bytes = case_a_version.read_bytes()
        self.assertFalse(case_a["generated"]["1"]["reused"])

        kana_path.write_text(
            render_slide_markdown(
                "case cache",
                [(1, title, "せいほんのぶんしょうです。")],
            ),
            encoding="utf-8",
        )
        mark_readings_current("1", pptx, config=self.project)
        self.assertEqual(
            get_lecture_status(pptx, config=self.project, settings=settings).report[
                "stale_audio"
            ],
            [1],
        )
        with patch("slidenarrator.workflow.VoicevoxEngine", factory):
            case_b = synthesize_audio(pptx, config=self.project, settings=settings)

        self.assertFalse(case_b["generated"]["1"]["reused"])
        self.assertNotEqual(
            case_b["generated"]["1"]["fingerprint"], case_a_fingerprint
        )
        self.assertTrue(case_a_version.is_file())
        self.assertEqual(case_a_version.read_bytes(), case_a_bytes)
        self.assertEqual(legacy_audio.read_bytes(), legacy_audio_bytes)
        self.assertEqual(narration_path.read_text(encoding="utf-8"), original_narration)

        case_c_project = replace(self.project, reading_mode="japanese")
        with patch("slidenarrator.workflow.VoicevoxEngine", factory):
            case_c = synthesize_audio(
                pptx, config=case_c_project, settings=settings
            )
            embedded = embed_lecture(
                pptx, config=self.project, settings=settings
            )
        self.assertFalse(case_c["generated"]["1"]["reused"])
        self.assertNotEqual(
            case_c["generated"]["1"]["fingerprint"],
            case_b["generated"]["1"]["fingerprint"],
        )
        self.assertTrue(
            (
                work_dir
                / "audio"
                / "japanese"
                / pptx.stem
                / "slide_001.wav"
            ).is_file()
        )
        self.assertEqual(
            Presentation(embedded["output"])
            .slides[0]
            .notes_slide.notes_text_frame.text.strip(),
            parse_slide_markdown(original_narration, label="narration")[1].body,
        )
        self.assertEqual(narration_path.read_text(encoding="utf-8"), original_narration)

    def test_mode_cache_preserves_and_reuses_v1_kana_audio(self) -> None:
        pptx = _make_presentation(self.input_dir / "modes.pptx", ["おなじです。"])
        work_dir = self._analyze(pptx)
        mark_readings_current("1", pptx, config=self.project)
        settings = Settings(sentence_pause=0, paragraph_pause=0)
        factory, engine = self._voice_engine()
        with patch("slidenarrator.workflow.VoicevoxEngine", factory):
            synthesize_audio(pptx, config=self.project, settings=settings)
        kana_path = work_dir / "audio" / "kana" / pptx.stem / "slide_001.wav"
        old_bytes = kana_path.read_bytes()

        status = get_lecture_status(pptx, config=self.project, settings=settings)
        legacy_fingerprint = _audio_fingerprint(
            slide=status.analysis["slides"][0],
            japanese_text=status.narration[1].body,
            reading_text=status.reading[1].body,
            settings=settings,
            dictionary=status.dictionary,
            reading_mode="kana",
            legacy=True,
        )
        state_path = work_dir / "state.json"
        state = json.loads(state_path.read_text(encoding="utf-8"))
        legacy_path = work_dir / "audio" / "versions" / "slide_001" / f"{legacy_fingerprint}.wav"
        legacy_path.write_bytes(old_bytes)
        state["audio"]["1"]["fingerprint"] = legacy_fingerprint
        state["audio"]["1"]["version_path"] = str(legacy_path.relative_to(work_dir))
        state["audio"]["1"].pop("reading_mode")
        state.pop("audio_modes")
        state.pop("speech_sources")
        state_path.write_text(json.dumps(state), encoding="utf-8")

        with patch(
            "slidenarrator.workflow.VoicevoxEngine",
            side_effect=AssertionError("Legacy WAV should be reused"),
        ):
            legacy = synthesize_audio(pptx, config=self.project, settings=settings)
        self.assertTrue(legacy["generated"]["1"]["reused"])

        japanese_project = replace(self.project, reading_mode="japanese")
        with patch("slidenarrator.workflow.VoicevoxEngine", factory):
            japanese = synthesize_audio(pptx, config=japanese_project, settings=settings)
        self.assertFalse(japanese["generated"]["1"]["reused"])
        self.assertNotEqual(
            japanese["generated"]["1"]["fingerprint"], legacy_fingerprint
        )
        self.assertEqual(kana_path.read_bytes(), old_bytes)
        self.assertTrue(
            (work_dir / "audio" / "japanese" / pptx.stem / "slide_001.wav").is_file()
        )
        with patch(
            "slidenarrator.workflow.VoicevoxEngine",
            side_effect=AssertionError("Both mode caches should be reused"),
        ):
            self.assertTrue(
                synthesize_audio(pptx, config=self.project, settings=settings)
                ["generated"]["1"]["reused"]
            )
            self.assertTrue(
                synthesize_audio(pptx, config=japanese_project, settings=settings)
                ["generated"]["1"]["reused"]
            )

    def test_japanese_notation_requires_a_reading_correction(self) -> None:
        project = replace(self.project, reading_mode="japanese")
        pptx = _make_presentation(self.input_dir / "formula.pptx", ["U_n = 1です。"])
        work_dir, _ = analyze_lecture(pptx, config=project)
        self.assertEqual(get_lecture_status(pptx, config=project).report["reading_review"], [1])
        with self.assertRaisesRegex(ValueError, "speech notation requires correction: 1"):
            synthesize_audio(pptx, pages="1", config=project)
        (work_dir / "narration_speech.md").write_text(
            render_slide_markdown("formula", [(1, "Slide 1", "ゆーえぬは1です。")]),
            encoding="utf-8",
        )
        mark_speech_current("1", pptx, config=project)
        self.assertEqual(get_lecture_status(pptx, config=project).report["reading_review"], [])

    def test_japanese_mode_keeps_english_sentence_routing(self) -> None:
        project = replace(self.project, reading_mode="japanese")
        text = "問いは「Can machines think?」です。"
        pptx = _make_presentation(self.input_dir / "english.pptx", [text])
        self._analyze(pptx)
        factory, _ = self._voice_engine()
        mixed = MagicMock()

        def fake_mixed(value: str, output_path: Path) -> float:
            output_path.parent.mkdir(parents=True, exist_ok=True)
            output_path.write_bytes(_wav_bytes(0.5))
            return 0.5

        mixed.synthesize_slide.side_effect = fake_mixed
        with (
            patch("slidenarrator.workflow.VoicevoxEngine", factory),
            patch("slidenarrator.workflow.create_english_engine") as english,
            patch("slidenarrator.workflow.MixedSpeechEngine", return_value=mixed),
        ):
            synthesize_audio(pptx, config=project)
        english.assert_called_once()
        self.assertEqual(mixed.synthesize_slide.call_args.args[0], text)

    def test_japanese_mode_regenerates_only_the_changed_page(self) -> None:
        project = replace(self.project, reading_mode="japanese")
        pptx = _make_presentation(
            self.input_dir / "japanese-partial.pptx", ["最初の説明。", "次の説明。"]
        )
        work_dir, _ = analyze_lecture(pptx, config=project)
        approve_scripts("1-2", pptx, config=project)
        settings = Settings(sentence_pause=0, paragraph_pause=0)
        factory, engine = self._voice_engine()
        with patch("slidenarrator.workflow.VoicevoxEngine", factory):
            synthesize_audio(pptx, config=project, settings=settings)
            audio_dir = work_dir / "audio" / "japanese" / pptx.stem
            untouched = (audio_dir / "slide_002.wav").read_bytes()
            narration_path = work_dir / "narration.md"
            original = narration_path.read_text(encoding="utf-8")
            narration_path.write_text(
                original.replace("最初の説明。", "最初の説明を変更。"),
                encoding="utf-8",
            )
            approve_scripts("1", pptx, config=project)
            engine.synthesize_slide.reset_mock()
            result = synthesize_audio(pptx, config=project, settings=settings)

        self.assertFalse(result["generated"]["1"]["reused"])
        self.assertTrue(result["generated"]["2"]["reused"])
        self.assertEqual(engine.synthesize_slide.call_count, 1)
        self.assertEqual(engine.synthesize_slide.call_args.args[0], "最初の説明を変更。")
        self.assertEqual((audio_dir / "slide_002.wav").read_bytes(), untouched)
        self.assertEqual(len(list((work_dir / "audio" / "versions" / "slide_001").glob("*.wav"))), 2)

    def test_japanese_mode_requires_approval_when_source_notes_are_revised(self) -> None:
        project = replace(self.project, reading_mode="japanese")
        pptx = _make_presentation(self.input_dir / "review.pptx", ["元のノートです。"])
        work_dir, _ = analyze_lecture(pptx, config=project)
        self.assertEqual(
            get_lecture_status(pptx, config=project).report["script_review_required"], []
        )
        narration = work_dir / "narration.md"
        narration.write_text(
            narration.read_text(encoding="utf-8").replace(
                "元のノートです。", "修正した講義台本です。"
            ),
            encoding="utf-8",
        )
        self.assertEqual(
            get_lecture_status(pptx, config=project).report["script_review_required"], [1]
        )
        with self.assertRaisesRegex(ValueError, "teacher review required: 1"):
            synthesize_audio(pptx, config=project)
        approve_scripts("1", pptx, config=project)
        self.assertEqual(
            get_lecture_status(pptx, config=project).report["script_review_required"], []
        )

    def test_cli_defaults_to_case_b_and_allows_case_c_override(self) -> None:
        pptx = _make_presentation(self.input_dir / "cli-modes.pptx", ["日本語の文章です。"])
        self._analyze(pptx)
        for requested_mode, expected_mode, expected_missing in (
            (None, "kana", True),
            ("japanese", "japanese", False),
        ):
            command = [
                sys.executable,
                "-m",
                "slidenarrator",
                "status",
                "--config",
                str(self.config_path),
                "--pptx",
                str(pptx),
            ]
            if requested_mode is not None:
                command.extend(["--reading-mode", requested_mode])
            result = subprocess.run(
                command,
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertIn(f"Reading mode: {expected_mode}", result.stdout)
            self.assertEqual("Kana narration missing: 1" in result.stdout, expected_missing)

    def test_reading_mode_defaults_to_kana_and_rejects_invalid_values(self) -> None:
        self.assertEqual(self.project.reading_mode, "kana")
        self.assertEqual(load_project_config(self.config_path).reading_mode, "kana")
        original = self.config_path.read_text(encoding="utf-8")
        self.config_path.write_text(
            original.replace('reading_mode = "kana"\n', ""), encoding="utf-8"
        )
        self.assertEqual(load_project_config(self.config_path).reading_mode, "kana")
        self.config_path.write_text(
            original.replace('reading_mode = "kana"', 'reading_mode = "unknown"'),
            encoding="utf-8",
        )
        with self.assertRaisesRegex(ValueError, "reading_mode"):
            load_project_config(self.config_path)


if __name__ == "__main__":
    unittest.main()
