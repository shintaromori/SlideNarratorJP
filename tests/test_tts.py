from __future__ import annotations

import tempfile
import wave
from array import array
from pathlib import Path
from unittest import TestCase

from slidenarrator.core import Settings, load_settings
from slidenarrator.tts import (
    AudioFormat,
    MixedSpeechEngine,
    remove_english_segments,
    split_speech_segments,
)


def _write_wave(path: Path, duration: float, amplitude: int, sample_rate: int) -> None:
    samples = array("h", [amplitude] * round(duration * sample_rate))
    path.parent.mkdir(parents=True, exist_ok=True)
    with wave.open(str(path), "wb") as audio:
        audio.setnchannels(1)
        audio.setsampwidth(2)
        audio.setframerate(sample_rate)
        audio.writeframes(samples.tobytes())


class FakeJapaneseEngine:
    def __init__(self) -> None:
        self.calls: list[str] = []

    def synthesize_slide(self, text: str, output_path: Path) -> float:
        self.calls.append(text)
        _write_wave(output_path, 0.1, 2000, 24000)
        return 0.1


class FakeEnglishEngine:
    def __init__(self) -> None:
        self.calls: list[tuple[str, AudioFormat]] = []

    def synthesize_segment(
        self, text: str, output_path: Path, audio_format: AudioFormat
    ) -> float:
        self.calls.append((text, audio_format))
        _write_wave(output_path, 0.05, 300, audio_format.sample_rate)
        return 0.05


class MixedSpeechTests(TestCase):
    def test_splits_english_sentence_without_routing_single_terms(self) -> None:
        text = "これは「Can machines think?」という問いです。ANNも出てきます。"

        segments = split_speech_segments(text)

        self.assertEqual(
            [(segment.language, segment.text) for segment in segments],
            [
                ("japanese", "これは"),
                ("english", "Can machines think?"),
                ("japanese", "という問いです。ANNも出てきます。"),
            ],
        )
        self.assertEqual(remove_english_segments(text), "これは「」という問いです。ANNも出てきます。")

    def test_mixes_engines_to_japanese_format_and_matches_volume(self) -> None:
        japanese = FakeJapaneseEngine()
        english = FakeEnglishEngine()
        settings = Settings(english_segment_pause=0.1)
        engine = MixedSpeechEngine(japanese, english, settings)

        with tempfile.TemporaryDirectory() as directory:
            output_path = Path(directory) / "mixed.wav"
            duration = engine.synthesize_slide(
                "これは「Can machines think?」という問いです。", output_path
            )

            with wave.open(str(output_path), "rb") as audio:
                self.assertEqual(
                    (audio.getnchannels(), audio.getsampwidth(), audio.getframerate()),
                    (1, 2, 24000),
                )
                self.assertAlmostEqual(duration, 0.45, places=2)
                frames = audio.readframes(audio.getnframes())
            samples = array("h")
            samples.frombytes(frames)
            english_samples = samples[4800:6000]
            self.assertTrue(english_samples)
            self.assertAlmostEqual(
                sum(abs(sample) for sample in english_samples) / len(english_samples),
                2000,
                delta=2,
            )

        self.assertEqual([text for text in japanese.calls], ["これは", "という問いです。"])
        self.assertEqual(
            english.calls,
            [("Can machines think?", AudioFormat(1, 2, 24000))],
        )

    def test_keeps_numeric_and_single_term_segments_around_english(self) -> None:
        segments = split_speech_segments("2026「Can machines think?」AI")

        self.assertEqual(
            [(segment.language, segment.text) for segment in segments],
            [
                ("japanese", "2026"),
                ("english", "Can machines think?"),
                ("japanese", "AI"),
            ],
        )

    def test_loads_english_tts_settings(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            config_path = Path(directory) / "config.toml"
            config_path.write_text(
                '[english_tts]\nengine = "macos_say"\nvoice = "Samantha"\n'
                "segment_pause = 0.4\n",
                encoding="utf-8",
            )

            settings = load_settings(config_path)

        self.assertEqual(settings.english_engine, "macos_say")
        self.assertEqual(settings.english_voice, "Samantha")
        self.assertEqual(settings.english_segment_pause, 0.4)
