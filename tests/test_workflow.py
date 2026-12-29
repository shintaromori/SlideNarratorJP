from __future__ import annotations

import hashlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
import wave
from pathlib import Path
from unittest.mock import MagicMock, patch

from PIL import Image
from pptx import Presentation

from slidenarrator.core import Settings
from slidenarrator.markdown import parse_slide_markdown, render_slide_markdown
from slidenarrator.project import ProjectConfig, work_slug
from slidenarrator.workflow import (
    analyze_lecture,
    approve_scripts,
    embed_lecture,
    get_lecture_status,
    mark_readings_current,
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
            audio_dir = work_dir / "audio" / pptx.stem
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


if __name__ == "__main__":
    unittest.main()
