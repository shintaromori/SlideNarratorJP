from __future__ import annotations

import math
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import wave
from array import array
from dataclasses import dataclass
from pathlib import Path
from statistics import median
from types import TracebackType
from typing import Literal, Protocol

from .core import (
    ENGLISH_PHRASE_PATTERN,
    Settings,
    VoicevoxClient,
    read_wav_duration,
    render_slide,
)
from .pronunciation import (
    PronunciationDictionary,
    sync_pronunciation_dictionary,
)

_JAPANESE_SEGMENT_CONTENT = re.compile(r"[ぁ-ゖァ-ヶ一-龯々A-Za-zＡ-Ｚａ-ｚ0-9０-９]")


class SpeechEngine(Protocol):
    def synthesize_slide(self, text: str, output_path: Path) -> float: ...


@dataclass(frozen=True)
class SpeechSegment:
    language: Literal["japanese", "english"]
    text: str


@dataclass(frozen=True)
class AudioFormat:
    channels: int
    sample_width: int
    sample_rate: int


class EnglishSegmentEngine(Protocol):
    def synthesize_segment(
        self, text: str, output_path: Path, audio_format: AudioFormat
    ) -> float: ...


def has_english_segment(text: str) -> bool:
    return ENGLISH_PHRASE_PATTERN.search(text) is not None


def remove_english_segments(text: str) -> str:
    return ENGLISH_PHRASE_PATTERN.sub("", text)


def split_speech_segments(text: str) -> list[SpeechSegment]:
    segments: list[SpeechSegment] = []
    cursor = 0
    for match in ENGLISH_PHRASE_PATTERN.finditer(text):
        japanese = text[cursor : match.start()].strip().strip("「」『』\"“”")
        if _JAPANESE_SEGMENT_CONTENT.search(japanese):
            segments.append(SpeechSegment("japanese", japanese))
        segments.append(SpeechSegment("english", match.group().strip()))
        cursor = match.end()

    japanese = text[cursor:].strip().strip("「」『』\"“”")
    if _JAPANESE_SEGMENT_CONTENT.search(japanese):
        segments.append(SpeechSegment("japanese", japanese))
    return segments


def _read_audio_format(path: Path) -> AudioFormat:
    with wave.open(str(path), "rb") as audio:
        if audio.getcomptype() != "NONE":
            raise ValueError(f"Audio is not uncompressed PCM: {path}")
        return AudioFormat(
            channels=audio.getnchannels(),
            sample_width=audio.getsampwidth(),
            sample_rate=audio.getframerate(),
        )


def _rms_and_peak(path: Path) -> tuple[float, int]:
    audio_format = _read_audio_format(path)
    if audio_format.channels != 1 or audio_format.sample_width != 2:
        raise ValueError("Mixed speech currently requires mono 16-bit PCM audio.")
    with wave.open(str(path), "rb") as audio:
        samples = array("h")
        samples.frombytes(audio.readframes(audio.getnframes()))
    if not samples:
        return 0.0, 0
    if samples.itemsize != 2:
        raise ValueError("The platform does not provide 16-bit signed audio samples.")
    if sys.byteorder != "little":
        samples.byteswap()
    squares = 0
    voiced_count = 0
    peak = 0
    for sample in samples:
        absolute = abs(sample)
        peak = max(peak, absolute)
        if absolute > 256:
            squares += sample * sample
            voiced_count += 1
    rms = math.sqrt(squares / voiced_count) if voiced_count else 0.0
    return rms, peak


def _match_volume(path: Path, target_rms: float) -> None:
    if target_rms <= 0:
        return
    audio_format = _read_audio_format(path)
    if audio_format.channels != 1 or audio_format.sample_width != 2:
        raise ValueError("Mixed speech currently requires mono 16-bit PCM audio.")
    with wave.open(str(path), "rb") as audio:
        params = audio.getparams()
        samples = array("h")
        samples.frombytes(audio.readframes(audio.getnframes()))
    if sys.byteorder != "little":
        samples.byteswap()
    current_rms, peak = _rms_and_peak(path)
    if current_rms <= 0 or peak <= 0:
        return
    gain = min(target_rms / current_rms, 0.98 * 32767 / peak)
    for index, sample in enumerate(samples):
        samples[index] = max(-32768, min(32767, round(sample * gain)))
    if sys.byteorder != "little":
        samples.byteswap()
    with wave.open(str(path), "wb") as audio:
        audio.setparams(params)
        audio.writeframes(samples.tobytes())


class MacOSSayEngine:
    def __init__(self, voice: str) -> None:
        if platform.system() != "Darwin":
            raise RuntimeError("macOS English speech requires the built-in say command.")
        self.say_command = shutil.which("say")
        self.afconvert_command = shutil.which("afconvert")
        if self.say_command is None or self.afconvert_command is None:
            raise RuntimeError("macOS say and afconvert commands are required.")
        if not voice.strip():
            raise ValueError("The macOS English voice name cannot be empty.")
        self.voice = voice
        voices = subprocess.run(
            [self.say_command, "-v", "?"],
            check=True,
            capture_output=True,
            text=True,
        )
        available_voices = voices.stdout + voices.stderr
        if not any(line.split()[:1] == [voice] for line in available_voices.splitlines()):
            raise ValueError(f"macOS English voice {voice!r} is unavailable.")

    def synthesize_segment(
        self, text: str, output_path: Path, audio_format: AudioFormat
    ) -> float:
        if not text.strip():
            raise ValueError("English speech segment cannot be empty.")
        if audio_format.sample_width != 2:
            raise ValueError("macOS English audio conversion requires 16-bit PCM.")
        output_path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(
            prefix="slidenarrator-say-", dir=output_path.parent
        ) as directory:
            aiff_path = Path(directory) / "segment.aiff"
            subprocess.run(
                [
                    self.say_command,
                    "-v",
                    self.voice,
                    "-o",
                    str(aiff_path),
                    text,
                ],
                check=True,
                capture_output=True,
                text=True,
            )
            subprocess.run(
                [
                    self.afconvert_command,
                    "-f",
                    "WAVE",
                    "-d",
                    f"LEI16@{audio_format.sample_rate}",
                    "-c",
                    str(audio_format.channels),
                    str(aiff_path),
                    str(output_path),
                ],
                check=True,
                capture_output=True,
                text=True,
            )
        if _read_audio_format(output_path) != audio_format:
            raise ValueError("macOS English audio format does not match Japanese audio.")
        return read_wav_duration(output_path)


def create_english_engine(settings: Settings) -> EnglishSegmentEngine:
    if settings.english_engine == "macos_say":
        return MacOSSayEngine(settings.english_voice)
    raise ValueError(f"Unsupported English TTS engine: {settings.english_engine}")


class VoicevoxEngine:
    def __init__(self, settings: Settings) -> None:
        self.settings = settings
        self.client = VoicevoxClient(settings.url)

    def __enter__(self) -> VoicevoxEngine:
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc_value: BaseException | None,
        traceback: TracebackType | None,
    ) -> None:
        self.client.__exit__(exc_type, exc_value, traceback)

    def validate_style(self) -> tuple[str, str]:
        speakers = self.client.get_speakers()
        found: tuple[str, str] | None = None
        for speaker in speakers:
            if not isinstance(speaker, dict) or not isinstance(
                speaker.get("styles"), list
            ):
                raise ValueError("VOICEVOX /speakers returned an invalid speaker entry.")
            name = speaker.get("name")
            if not isinstance(name, str):
                raise ValueError("VOICEVOX /speakers returned a speaker without a name.")
            for style in speaker["styles"]:
                if (
                    not isinstance(style, dict)
                    or isinstance(style.get("id"), bool)
                    or not isinstance(style.get("id"), int)
                    or not isinstance(style.get("name"), str)
                ):
                    raise ValueError("VOICEVOX /speakers returned an invalid style entry.")
                if style["id"] == self.settings.speaker:
                    found = (name, style["name"])
        if found is None:
            raise ValueError(
                f"VOICEVOX style ID {self.settings.speaker} is unavailable."
            )
        if self.settings.speaker == 2 and found != ("四国めたん", "ノーマル"):
            raise ValueError(
                "VOICEVOX style ID 2 is not 四国めたん・ノーマル in this engine."
            )
        return found

    def sync_pronunciations(
        self, dictionary: PronunciationDictionary
    ) -> tuple[int, int, int]:
        return sync_pronunciation_dictionary(dictionary, self.client)

    def synthesize_slide(self, text: str, output_path: Path) -> float:
        return render_slide(text, output_path, self.client, self.settings)


class MixedSpeechEngine:
    def __init__(
        self,
        japanese_engine: SpeechEngine,
        english_engine: EnglishSegmentEngine,
        settings: Settings,
    ) -> None:
        self.japanese_engine = japanese_engine
        self.english_engine = english_engine
        self.settings = settings

    def synthesize_slide(self, text: str, output_path: Path) -> float:
        segments = split_speech_segments(text)
        if not any(segment.language == "english" for segment in segments):
            return self.japanese_engine.synthesize_slide(text, output_path)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(
            prefix=f".{output_path.stem}.segments.",
            dir=output_path.parent,
        ) as directory:
            temp_dir = Path(directory)
            clip_paths: list[Path] = []
            japanese_formats: list[AudioFormat] = []
            for index, segment in enumerate(segments):
                clip_path = temp_dir / f"segment_{index:03d}.wav"
                if segment.language == "japanese":
                    self.japanese_engine.synthesize_slide(segment.text, clip_path)
                    japanese_formats.append(_read_audio_format(clip_path))
                clip_paths.append(clip_path)

            audio_format = (
                japanese_formats[0]
                if japanese_formats
                else AudioFormat(channels=1, sample_width=2, sample_rate=24000)
            )
            if any(found != audio_format for found in japanese_formats[1:]):
                raise ValueError("VOICEVOX audio format changed within a slide.")
            if audio_format.channels != 1 or audio_format.sample_width != 2:
                raise ValueError("Mixed speech currently requires mono 16-bit PCM audio.")

            for index, segment in enumerate(segments):
                if segment.language == "english":
                    self.english_engine.synthesize_segment(
                        segment.text, clip_paths[index], audio_format
                    )

            japanese_levels = [
                _rms_and_peak(clip_paths[index])[0]
                for index, segment in enumerate(segments)
                if segment.language == "japanese"
            ]
            reference_rms = median(level for level in japanese_levels if level > 0) if any(
                level > 0 for level in japanese_levels
            ) else 0.0
            if reference_rms:
                for index, segment in enumerate(segments):
                    if segment.language == "english":
                        _match_volume(clip_paths[index], reference_rms)

            combined_path = temp_dir / "combined.wav"
            with wave.open(str(combined_path), "wb") as combined:
                combined.setnchannels(audio_format.channels)
                combined.setsampwidth(audio_format.sample_width)
                combined.setframerate(audio_format.sample_rate)
                for index, clip_path in enumerate(clip_paths):
                    with wave.open(str(clip_path), "rb") as clip:
                        if _read_audio_format(clip_path) != audio_format:
                            raise ValueError("Mixed speech audio formats do not match.")
                        combined.writeframesraw(clip.readframes(clip.getnframes()))
                    if index < len(clip_paths) - 1:
                        combined.writeframesraw(
                            bytes(audio_format.sample_width * audio_format.channels)
                            * round(
                                self.settings.english_segment_pause
                                * audio_format.sample_rate
                            )
                        )
            combined_path.replace(output_path)

        return read_wav_duration(output_path)
