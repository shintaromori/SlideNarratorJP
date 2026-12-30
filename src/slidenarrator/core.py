from __future__ import annotations

import argparse
import io
import math
import re
import tempfile
import tomllib
import wave
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any, Iterator

import requests


ENGLISH_PHRASE_PATTERN = re.compile(
    r"(?<![A-Za-z])"
    r"[A-Za-z]+(?:['’-][A-Za-z]+)*(?:[ \t]+[A-Za-z]+(?:['’-][A-Za-z]+)*)+"
    r"[.!?]?(?![A-Za-z])"
)


@dataclass(frozen=True)
class Settings:
    url: str = "http://127.0.0.1:50021"
    speaker: int = 2
    speed: float = 1.0
    pitch: float = 0.0
    intonation: float = 1.0
    volume: float = 1.0
    sentence_pause: float = 0.5
    paragraph_pause: float = 1.2
    slide_pause: float = 1.0
    english_engine: str = "macos_say"
    english_voice: str = "Samantha"
    english_segment_pause: float = 0.25


def project_root() -> Path:
    return Path(__file__).resolve().parents[2]


def load_settings(config_path: Path | None = None) -> Settings:
    path = config_path or project_root() / "config.toml"
    with path.open("rb") as config_file:
        config = tomllib.load(config_file)

    unknown_sections = set(config) - {
        "voicevox",
        "timing",
        "english_tts",
        "paths",
        "dictionaries",
        "workflow",
    }
    if unknown_sections:
        raise ValueError(f"Unknown config section(s): {', '.join(sorted(unknown_sections))}")

    settings = Settings()
    values: dict[str, Any] = {}
    sections = {
        "voicevox": {"url", "speaker", "speed", "pitch", "intonation", "volume"},
        "timing": {"sentence_pause", "paragraph_pause", "slide_pause"},
    }
    for section_name, allowed_keys in sections.items():
        section = config.get(section_name, {})
        if not isinstance(section, dict):
            raise ValueError(f"Config section [{section_name}] must be a table.")
        unknown_keys = set(section) - allowed_keys
        if unknown_keys:
            raise ValueError(
                f"Unknown key(s) in [{section_name}]: {', '.join(sorted(unknown_keys))}"
            )
        values.update(section)

    english_tts = config.get("english_tts", {})
    if not isinstance(english_tts, dict):
        raise ValueError("Config section [english_tts] must be a table.")
    unknown_english_keys = set(english_tts) - {"engine", "voice", "segment_pause"}
    if unknown_english_keys:
        raise ValueError(
            "Unknown key(s) in [english_tts]: "
            + ", ".join(sorted(unknown_english_keys))
        )
    values.update(
        {
            "english_engine": english_tts.get("engine", settings.english_engine),
            "english_voice": english_tts.get("voice", settings.english_voice),
            "english_segment_pause": english_tts.get(
                "segment_pause", settings.english_segment_pause
            ),
        }
    )

    for key, value in values.items():
        default = getattr(settings, key)
        if isinstance(default, float):
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                raise ValueError(f"Config value {key!r} must be a number.")
            values[key] = float(value)
        elif type(value) is not type(default):
            raise ValueError(f"Config value {key!r} has the wrong type.")

    return validate_settings(replace(settings, **values))


def validate_settings(settings: Settings) -> Settings:
    if not settings.url.strip():
        raise ValueError("VOICEVOX URL cannot be empty.")
    if settings.speaker < 0:
        raise ValueError("VOICEVOX speaker ID must be zero or greater.")
    if not math.isfinite(settings.speed) or settings.speed <= 0:
        raise ValueError("speed must be a finite number greater than zero.")
    if not math.isfinite(settings.pitch):
        raise ValueError("pitch must be finite.")
    if not math.isfinite(settings.intonation) or settings.intonation < 0:
        raise ValueError("intonation must be a finite number zero or greater.")
    if not math.isfinite(settings.volume) or settings.volume < 0:
        raise ValueError("volume must be a finite number zero or greater.")
    if not settings.english_engine.strip():
        raise ValueError("english_engine cannot be empty.")
    if not settings.english_voice.strip():
        raise ValueError("english_voice cannot be empty.")
    if settings.english_engine != "macos_say":
        raise ValueError(
            f"Unsupported English TTS engine: {settings.english_engine}"
        )
    for name in ("sentence_pause", "paragraph_pause", "slide_pause"):
        value = getattr(settings, name)
        if not math.isfinite(value) or value < 0:
            raise ValueError(f"{name} must be a finite number zero or greater.")
    if (
        not math.isfinite(settings.english_segment_pause)
        or settings.english_segment_pause < 0
    ):
        raise ValueError(
            "english_segment_pause must be a finite number zero or greater."
        )
    return replace(settings, url=settings.url.rstrip("/"))


def add_voice_override_arguments(
    parser: argparse.ArgumentParser, *, include_pauses: bool = False
) -> None:
    parser.add_argument("--url", help="一時的にVOICEVOX API URLを変更")
    parser.add_argument("--speaker", type=int, help="一時的に話者スタイルIDを変更")
    parser.add_argument("--speed", type=float, help="一時的に読み上げ速度を変更")
    parser.add_argument("--pitch", type=float, help="一時的に声の高さを変更")
    parser.add_argument("--intonation", type=float, help="一時的に抑揚を変更")
    parser.add_argument("--volume", type=float, help="一時的に音量を変更")
    if include_pauses:
        parser.add_argument("--sentence-pause", type=float, help="文末の無音時間（秒）")
        parser.add_argument("--paragraph-pause", type=float, help="段落末の無音時間（秒）")


def apply_voice_overrides(settings: Settings, args: argparse.Namespace) -> Settings:
    fields = ("url", "speaker", "speed", "pitch", "intonation", "volume")
    if hasattr(args, "sentence_pause"):
        fields += ("sentence_pause", "paragraph_pause")
    updates = {
        field: getattr(args, field)
        for field in fields
        if getattr(args, field, None) is not None
    }
    return validate_settings(replace(settings, **updates))


def audio_directory_for(pptx_path: Path, audio_root: Path | None = None) -> Path:
    if audio_root is not None:
        base = audio_root
    elif pptx_path.parent.name.casefold() == "pptx":
        base = pptx_path.parent.parent / "audio"
    else:
        base = project_root() / "audio"
    return base / pptx_path.stem


def slide_audio_path(audio_dir: Path, page: int) -> Path:
    return audio_dir / f"slide_{page:03d}.wav"


def parse_page_selector(selector: str, page_count: int) -> list[int]:
    if page_count < 1:
        raise ValueError("PowerPointにスライドがありません。")
    pages: set[int] = set()
    tokens = selector.split(",")
    if not tokens or any(not token.strip() for token in tokens):
        raise ValueError("ページ指定が空です。例: 3,5,10-12")

    for raw_token in tokens:
        token = raw_token.strip()
        if "-" in token:
            parts = token.split("-")
            if len(parts) != 2 or not all(part.strip().isdigit() for part in parts):
                raise ValueError(f"不正なページ範囲: {token!r}")
            start, end = (int(part.strip()) for part in parts)
            if start > end:
                raise ValueError(f"ページ範囲の開始が終了より大きいです: {token!r}")
            selected = range(start, end + 1)
        else:
            if not token.isdigit():
                raise ValueError(f"不正なページ番号: {token!r}")
            selected = (int(token),)

        for page in selected:
            if not 1 <= page <= page_count:
                raise ValueError(f"ページ番号 {page} は1～{page_count}の範囲外です。")
            pages.add(page)
    return sorted(pages)


def parse_integer_list(value: str, *, minimum: int = 0) -> list[int]:
    parts = value.split(",")
    if not parts or any(not part.strip() for part in parts):
        raise ValueError("値をカンマ区切りで指定してください。")
    result: list[int] = []
    for part in parts:
        try:
            number = int(part.strip())
        except ValueError as exc:
            raise ValueError(f"整数ではありません: {part!r}") from exc
        if number < minimum:
            raise ValueError(f"値は{minimum}以上で指定してください: {number}")
        result.append(number)
    return list(dict.fromkeys(result))


def parse_float_list(value: str) -> list[float]:
    parts = value.split(",")
    if not parts or any(not part.strip() for part in parts):
        raise ValueError("値をカンマ区切りで指定してください。")
    result: list[float] = []
    for part in parts:
        try:
            number = float(part.strip())
        except ValueError as exc:
            raise ValueError(f"数値ではありません: {part!r}") from exc
        if not math.isfinite(number) or number <= 0:
            raise ValueError(f"読み上げ速度は有限の正数で指定してください: {part!r}")
        result.append(number)
    return list(dict.fromkeys(result))


def get_notes_text(slide: Any) -> str:
    if not slide.has_notes_slide:
        return ""
    frame = slide.notes_slide.notes_text_frame
    return frame.text.strip() if frame is not None else ""


def split_sentences(paragraph: str) -> list[str]:
    parts = re.split(r"(?<=[。！？])", paragraph)
    sentences: list[str] = []
    closing_marks = "」』）)】〕〉》”’\"'"
    for part in parts:
        sentence = part.strip()
        if not sentence:
            continue
        prefix_length = len(sentence) - len(sentence.lstrip(closing_marks))
        if prefix_length and sentences:
            sentences[-1] += sentence[:prefix_length]
            sentence = sentence[prefix_length:].strip()
        if sentence:
            sentences.append(sentence)
    return sentences


def sentence_units(
    text: str, sentence_pause: float, paragraph_pause: float
) -> Iterator[tuple[str, float]]:
    paragraphs = [line.strip() for line in text.splitlines() if line.strip()]
    for paragraph_index, paragraph in enumerate(paragraphs):
        sentences = split_sentences(paragraph)
        for sentence_index, sentence in enumerate(sentences):
            is_paragraph_end = (
                sentence_index == len(sentences) - 1
                and paragraph_index < len(paragraphs) - 1
            )
            yield sentence, paragraph_pause if is_paragraph_end else sentence_pause


def estimate_speech_duration(
    text: str,
    *,
    speed: float,
    sentence_pause: float,
    paragraph_pause: float,
) -> tuple[float, float]:
    kana_count = len(re.findall(r"[ぁ-ゖァ-ヶー]", text))
    english_phrases = ENGLISH_PHRASE_PATTERN.findall(text)
    english_word_count = sum(
        len(re.findall(r"[A-Za-z]+(?:['’-][A-Za-z]+)*", phrase))
        for phrase in english_phrases
    )
    if kana_count == 0 and english_word_count == 0:
        return 0.0, 0.0
    pause_seconds = sum(
        pause
        for _, pause in sentence_units(text, sentence_pause, paragraph_pause)
    )
    fastest = (
        kana_count / (380 * speed) * 60
        + english_word_count / 180 * 60
        + pause_seconds
    )
    slowest = (
        kana_count / (330 * speed) * 60
        + english_word_count / 140 * 60
        + pause_seconds
    )
    return fastest, slowest


def estimate_japanese_speech_duration(
    text: str,
    *,
    speed: float,
    sentence_pause: float,
    paragraph_pause: float,
) -> tuple[float, float]:
    english_phrases = ENGLISH_PHRASE_PATTERN.findall(text)
    japanese_text = ENGLISH_PHRASE_PATTERN.sub("", text)
    kana_count = len(re.findall(r"[ぁ-ゖァ-ヶー]", japanese_text))
    kanji_count = len(re.findall(r"[一-龯々〆]", japanese_text))
    digit_count = len(re.findall(r"[0-9０-９]", japanese_text))
    latin_count = len(re.findall(r"[A-Za-zＡ-Ｚａ-ｚ]", japanese_text))
    english_words = sum(
        len(re.findall(r"[A-Za-z]+(?:['’-][A-Za-z]+)*", phrase))
        for phrase in english_phrases
    )
    if not any((kana_count, kanji_count, digit_count, latin_count, english_words)):
        return 0.0, 0.0
    pause_seconds = sum(
        pause for _, pause in sentence_units(text, sentence_pause, paragraph_pause)
    )
    minimum_units = kana_count + kanji_count + digit_count + latin_count * 0.5
    maximum_units = kana_count + kanji_count * 4 + digit_count * 4 + latin_count * 3
    return (
        minimum_units / (380 * speed) * 60 + english_words / 180 * 60 + pause_seconds,
        maximum_units / (330 * speed) * 60 + english_words / 140 * 60 + pause_seconds,
    )


class VoicevoxClient:
    def __init__(self, url: str) -> None:
        self.url = url.rstrip("/")
        self.session = requests.Session()

    def __enter__(self) -> VoicevoxClient:
        return self

    def __exit__(self, *_: object) -> None:
        self.session.close()

    def get_speakers(self) -> list[dict[str, Any]]:
        response = self.session.get(f"{self.url}/speakers", timeout=30)
        response.raise_for_status()
        speakers = response.json()
        if not isinstance(speakers, list):
            raise ValueError("VOICEVOX /speakers returned an unexpected response.")
        return speakers

    def get_user_dict(self) -> dict[str, dict[str, Any]]:
        response = self.session.get(f"{self.url}/user_dict", timeout=30)
        response.raise_for_status()
        words = response.json()
        if not isinstance(words, dict) or not all(
            isinstance(word, dict) for word in words.values()
        ):
            raise ValueError("VOICEVOX /user_dict returned an unexpected response.")
        return words

    def add_user_dict_word(
        self,
        *,
        surface: str,
        pronunciation: str,
        accent_type: int,
        word_type: str,
        priority: int,
    ) -> str:
        response = self.session.post(
            f"{self.url}/user_dict_word",
            params={
                "surface": surface,
                "pronunciation": pronunciation,
                "accent_type": accent_type,
                "word_type": word_type,
                "priority": priority,
            },
            timeout=30,
        )
        response.raise_for_status()
        word_uuid = response.json()
        if not isinstance(word_uuid, str) or not word_uuid:
            raise ValueError("VOICEVOX /user_dict_word returned an unexpected response.")
        return word_uuid

    def delete_user_dict_word(self, word_uuid: str) -> None:
        response = self.session.delete(
            f"{self.url}/user_dict_word/{word_uuid}", timeout=30
        )
        response.raise_for_status()

    def audio_query(self, text: str, settings: Settings) -> dict[str, Any]:
        if not text.strip():
            raise ValueError("読み上げる文章が空です。")

        query_response = self.session.post(
            f"{self.url}/audio_query",
            params={"text": text, "speaker": settings.speaker},
            timeout=120,
        )
        query_response.raise_for_status()
        query = query_response.json()
        if not isinstance(query, dict):
            raise ValueError("VOICEVOX /audio_query returned an unexpected response.")
        return query

    def mora_data(
        self, accent_phrases: list[dict[str, Any]], settings: Settings
    ) -> list[dict[str, Any]]:
        response = self.session.post(
            f"{self.url}/mora_data",
            params={"speaker": settings.speaker},
            json=accent_phrases,
            timeout=120,
        )
        response.raise_for_status()
        moras = response.json()
        if not isinstance(moras, list) or len(moras) != len(accent_phrases) or not all(
            isinstance(phrase, dict) for phrase in moras
        ):
            raise ValueError("VOICEVOX /mora_data returned an unexpected response.")
        return moras

    def synthesize_query(
        self, query: dict[str, Any], settings: Settings
    ) -> bytes:
        payload = dict(query)
        payload.update(
            {
                "speedScale": settings.speed,
                "pitchScale": settings.pitch,
                "intonationScale": settings.intonation,
                "volumeScale": settings.volume,
                "prePhonemeLength": 0.0,
                "postPhonemeLength": 0.0,
                "pauseLengthScale": 1.0,
            }
        )

        response = self.session.post(
            f"{self.url}/synthesis",
            params={"speaker": settings.speaker},
            json=payload,
            timeout=300,
        )
        response.raise_for_status()
        if not response.content.startswith(b"RIFF") or response.content[8:12] != b"WAVE":
            raise ValueError("VOICEVOX returned data that is not a WAV file.")
        return response.content

    def synthesize(self, text: str, settings: Settings) -> bytes:
        return self.synthesize_query(self.audio_query(text, settings), settings)


def read_wav_duration(path: Path) -> float:
    try:
        with wave.open(str(path), "rb") as audio:
            sample_rate = audio.getframerate()
            if sample_rate <= 0:
                raise ValueError(f"WAV sample rate is invalid: {path}")
            return audio.getnframes() / sample_rate
    except (wave.Error, EOFError) as exc:
        raise ValueError(f"WAV file is invalid: {path}") from exc


def add_silence(destination: wave.Wave_write, seconds: float) -> None:
    frames_remaining = round(seconds * destination.getframerate())
    if frames_remaining <= 0:
        return
    sample_width = destination.getsampwidth()
    channels = destination.getnchannels()
    silence_sample = b"\x80" if sample_width == 1 else bytes(sample_width)
    while frames_remaining:
        chunk_frames = min(frames_remaining, 8192)
        destination.writeframesraw(silence_sample * channels * chunk_frames)
        frames_remaining -= chunk_frames


def render_slide(
    text: str, output_path: Path, client: VoicevoxClient, settings: Settings
) -> float:
    units = list(sentence_units(text, settings.sentence_pause, settings.paragraph_pause))
    if not units:
        raise ValueError("読み上げる文章が空です。")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        dir=output_path.parent,
        prefix=f".{output_path.stem}.",
        suffix=".wav",
        delete=False,
    ) as temporary_file:
        temporary_path = Path(temporary_file.name)

    try:
        with wave.open(str(temporary_path), "wb") as destination:
            expected_format: tuple[int, int, int] | None = None
            for sentence_index, (sentence, pause) in enumerate(units, 1):
                print(f"  文 {sentence_index}/{len(units)}", flush=True)
                data = client.synthesize(sentence, settings)
                with wave.open(io.BytesIO(data), "rb") as source:
                    if source.getcomptype() != "NONE":
                        raise ValueError("VOICEVOX returned a compressed WAV stream.")
                    audio_format = (
                        source.getnchannels(),
                        source.getsampwidth(),
                        source.getframerate(),
                    )
                    if expected_format is None:
                        expected_format = audio_format
                        destination.setnchannels(audio_format[0])
                        destination.setsampwidth(audio_format[1])
                        destination.setframerate(audio_format[2])
                    elif audio_format != expected_format:
                        raise ValueError("VOICEVOX WAV format changed within a slide.")
                    destination.writeframesraw(source.readframes(source.getnframes()))
                add_silence(destination, pause)
        temporary_path.replace(output_path)
    finally:
        temporary_path.unlink(missing_ok=True)

    return read_wav_duration(output_path)
