from __future__ import annotations

import io
import json
import tempfile
import unittest
import wave
from pathlib import Path
from unittest.mock import Mock
from zipfile import ZipFile

from lxml import etree
from pptx import Presentation

from slidenarrator.core import (
    Settings,
    estimate_speech_duration,
    parse_page_selector,
    read_wav_duration,
    sentence_units,
)
from slidenarrator.embed import (
    A_NS,
    CONTENT_TYPES_NS,
    P_NS,
    P14_NS,
    R_NS,
    REL_MEDIA,
    SHAPE_NAME_PREFIX,
    _set_slide_transition,
    embed_presentation,
)
from slidenarrator.generate import build_parser as build_generate_parser
from slidenarrator.generate import generate_pages
from slidenarrator.pronunciation import (
    PronunciationDictionary,
    PronunciationEntry,
    generate_pronunciation_previews,
    load_pronunciation_dictionary,
    sync_pronunciation_dictionary,
)


def _wav_bytes(duration: float, sample_rate: int = 8000) -> bytes:
    stream = io.BytesIO()
    with wave.open(stream, "wb") as audio:
        audio.setnchannels(1)
        audio.setsampwidth(2)
        audio.setframerate(sample_rate)
        audio.writeframes(b"\x00\x00" * round(duration * sample_rate))
    return stream.getvalue()


def _presentation_with_notes(path: Path, note_texts: list[str]) -> Path:
    presentation = Presentation()
    for text in note_texts:
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        slide.notes_slide.notes_text_frame.text = text
    presentation.save(path)
    return path


class PageAndPauseTests(unittest.TestCase):
    def test_page_selector_accepts_lists_and_ranges(self) -> None:
        self.assertEqual(parse_page_selector("3,5,10-12", 12), [3, 5, 10, 11, 12])

    def test_page_selector_rejects_out_of_range_pages(self) -> None:
        with self.assertRaisesRegex(ValueError, "範囲外"):
            parse_page_selector("2,7", 6)

    def test_paragraph_pause_replaces_sentence_pause(self) -> None:
        self.assertEqual(
            list(sentence_units("いち。に。\nさん。", 0.5, 1.2)),
            [("いち。", 0.5), ("に。", 1.2), ("さん。", 0.5)],
        )

    def test_duration_estimate_uses_kana_speed_range_and_configured_pauses(self) -> None:
        fastest, slowest = estimate_speech_duration(
            "あいう。えお。\nかき。",
            speed=1.0,
            sentence_pause=0.5,
            paragraph_pause=1.2,
        )
        self.assertAlmostEqual(fastest, 7 / 380 * 60 + 2.2)
        self.assertAlmostEqual(slowest, 7 / 330 * 60 + 2.2)

    def test_duration_estimate_returns_zero_for_non_kana_text(self) -> None:
        self.assertEqual(
            estimate_speech_duration(
                "U_n = 1",
                speed=1.0,
                sentence_pause=0.5,
                paragraph_pause=1.2,
            ),
            (0.0, 0.0),
        )


class AudioGenerationTests(unittest.TestCase):
    def test_only_selected_page_is_written(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            pptx = _presentation_with_notes(
                root / "notes.pptx", ["いち。", "に。", "さん。"]
            )
            presentation = Presentation(pptx)
            audio_dir = root / "audio"
            audio_dir.mkdir()
            existing = audio_dir / "slide_001.wav"
            existing.write_bytes(b"keep this existing audio")
            client = Mock()
            client.synthesize.return_value = _wav_bytes(0.01)

            generate_pages(
                presentation,
                [2],
                audio_dir,
                client,
                Settings(sentence_pause=0, paragraph_pause=0),
            )

            self.assertEqual(existing.read_bytes(), b"keep this existing audio")
            self.assertTrue((audio_dir / "slide_002.wav").is_file())
            self.assertFalse((audio_dir / "slide_003.wav").exists())
            self.assertEqual(client.synthesize.call_count, 1)

    def test_pronunciation_dictionary_replaces_hiragana_aliases(self) -> None:
        dictionary = load_pronunciation_dictionary(
            Path(__file__).parents[1] / "dictionaries" / "common.json"
        )

        self.assertEqual(
            dictionary.replace_aliases("あらん・ちゅーりんぐとじょんまっかーしー。"),
            "アランチューリングとジョンマッカーシー。",
        )
        confirmed = [entry for entry in dictionary.entries if entry.status == "confirmed"]
        self.assertEqual(
            {entry.id for entry in confirmed},
            {"alan-turing", "john-von-neumann", "john-mccarthy", "arthur-samuel"},
        )
        self.assertTrue(all(entry.accent_type == 0 for entry in confirmed))
        self.assertEqual(
            dictionary.replace_aliases("ぷろじぇくと に ご ぜろ いち"),
            "プロジェクトニゴゼロイチ",
        )

    def test_user_dictionary_sync_skips_entries_without_initial_accents(self) -> None:
        active_entry = PronunciationEntry(
            id="alan-turing",
            surface="アランチューリング",
            pronunciation="アランチューリング",
            aliases=("あらん・ちゅーりんぐ",),
            accent_type=0,
            preview_accents=("flat", "head", "tail"),
            word_type="PROPER_NOUN",
            priority=5,
            status="provisional",
        )
        unconfirmed_entry = PronunciationEntry(
            id="pending-name",
            surface="ミカクテイゴ",
            pronunciation="ミカクテイゴ",
            aliases=("みかくていご",),
            accent_type=None,
            preview_accents=("flat", "head", "tail"),
            word_type="PROPER_NOUN",
            priority=5,
        )
        client = Mock()

        self.assertEqual(
            sync_pronunciation_dictionary(
                PronunciationDictionary((unconfirmed_entry,)), client
            ),
            (0, 0, 1),
        )
        client.get_user_dict.assert_not_called()
        client.reset_mock()
        client.get_user_dict.return_value = {}

        self.assertEqual(
            sync_pronunciation_dictionary(
                PronunciationDictionary((active_entry, unconfirmed_entry)), client
            ),
            (1, 0, 1),
        )

        client.add_user_dict_word.assert_called_once_with(
            surface="アランチューリング",
            pronunciation="アランチューリング",
            accent_type=0,
            word_type="PROPER_NOUN",
            priority=5,
        )

    def test_dictionary_can_apply_multiple_accent_phrases(self) -> None:
        entry = {
            "id": "yamada-taro",
            "surface": "ヤマダタロウ",
            "pronunciation": "ヤマダタロウ",
            "aliases": ["やまだたろう"],
            "accent_type": None,
            "accent_phrases": [
                {
                    "surface": "ヤマダ",
                    "pronunciation": "ヤマダ",
                    "accent_type": 0,
                },
                {
                    "surface": "タロウ",
                    "pronunciation": "タロウ",
                    "accent_type": 0,
                },
            ],
            "preview_accents": ["flat"],
            "word_type": "PROPER_NOUN",
            "priority": 5,
            "status": "confirmed",
        }
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "dictionary.json"
            path.write_text(
                json.dumps({"version": 1, "entries": [entry]}, ensure_ascii=False),
                encoding="utf-8",
            )
            dictionary = load_pronunciation_dictionary(path)

        self.assertEqual(
            dictionary.replace_aliases("やまだたろうさん"),
            "ヤマダ タロウさん",
        )
        client = Mock()
        client.get_user_dict.return_value = {}
        self.assertEqual(
            sync_pronunciation_dictionary(dictionary, client),
            (2, 0, 0),
        )
        self.assertEqual(client.add_user_dict_word.call_count, 2)

    def test_user_dictionary_sync_adds_missing_words_without_overwriting(self) -> None:
        entry = PronunciationEntry(
            id="alan-turing",
            surface="アランチューリング",
            pronunciation="アランチューリング",
            aliases=("あらん・ちゅーりんぐ",),
            accent_type=2,
            preview_accents=("flat", "head", "tail"),
            word_type="PROPER_NOUN",
            priority=5,
        )
        dictionary = PronunciationDictionary((entry,))
        client = Mock()
        client.get_user_dict.return_value = {}

        self.assertEqual(sync_pronunciation_dictionary(dictionary, client), (1, 0, 0))
        client.add_user_dict_word.assert_called_once_with(
            surface="アランチューリング",
            pronunciation="アランチューリング",
            accent_type=2,
            word_type="PROPER_NOUN",
            priority=5,
        )

        client.reset_mock()
        client.get_user_dict.return_value = {
            "existing-id": {
                "surface": "アランチューリング",
                "pronunciation": "アランチューリング",
                "accent_type": 2,
            }
        }
        self.assertEqual(sync_pronunciation_dictionary(dictionary, client), (0, 1, 0))
        client.add_user_dict_word.assert_not_called()

        client.get_user_dict.return_value["existing-id"]["accent_type"] = 1
        with self.assertRaisesRegex(ValueError, "異なる設定"):
            sync_pronunciation_dictionary(dictionary, client)
        client.add_user_dict_word.assert_not_called()

    def test_preview_generates_accent_variants_and_cleans_temporary_words(self) -> None:
        dictionary = load_pronunciation_dictionary(
            Path(__file__).parents[1] / "dictionaries" / "common.json"
        )
        client = Mock()
        client.get_user_dict.return_value = {}
        client.add_user_dict_word.side_effect = [
            f"temp-{index}" for index in range(len(dictionary.entries))
        ]
        client.audio_query.side_effect = lambda text, settings: {
            "accent_phrases": [
                {
                    "accent": 8,
                    "moras": [{}] * (9 if text.endswith("は。") else 8),
                }
            ]
        }
        client.mora_data.side_effect = lambda phrases, settings: phrases
        client.synthesize_query.return_value = _wav_bytes(0.01)

        with tempfile.TemporaryDirectory() as directory:
            output_dir = Path(directory) / "preview"
            manifest = generate_pronunciation_previews(
                dictionary,
                client,
                Settings(speaker=2),
                output_dir,
            )

            expected_previews = sum(
                len(entry.preview_accents) for entry in dictionary.entries
            )
            self.assertEqual(len(manifest), expected_previews)
            self.assertEqual(len(list(output_dir.glob("*.wav"))), expected_previews)
            self.assertTrue((output_dir / "manifest.json").is_file())
            self.assertEqual(
                [item["accent_type"] for item in manifest[:3]], [0, 1, 8]
            )
            self.assertEqual(client.add_user_dict_word.call_count, len(dictionary.entries))
            self.assertEqual(
                [call.args[0] for call in client.delete_user_dict_word.call_args_list],
                [f"temp-{index}" for index in range(len(dictionary.entries))],
            )
            self.assertEqual(client.get_user_dict.call_count, 2)
            self.assertEqual(
                [
                    call.args[0]["accent_phrases"][0]["accent"]
                    for call in client.synthesize_query.call_args_list[:3]
                ],
                [9, 1, 8],
            )
            self.assertEqual(client.mora_data.call_count, expected_previews)

    def test_generate_pages_replaces_alias_only_when_dictionary_is_enabled(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            pptx = _presentation_with_notes(
                root / "notes.pptx",
                ["あらん・ちゅーりんぐです。みかくていご。"],
            )
            presentation = Presentation(pptx)
            client = Mock()
            client.synthesize.return_value = _wav_bytes(0.01)
            entry = PronunciationEntry(
                id="alan-turing",
                surface="アランチューリング",
                pronunciation="アランチューリング",
                aliases=("あらん・ちゅーりんぐ",),
                accent_type=1,
                preview_accents=("flat", "head", "tail"),
                word_type="PROPER_NOUN",
                priority=5,
                status="confirmed",
            )
            unconfirmed_entry = PronunciationEntry(
                id="pending-name",
                surface="ミカクテイゴ",
                pronunciation="ミカクテイゴ",
                aliases=("みかくていご",),
                accent_type=None,
                preview_accents=("flat", "head", "tail"),
                word_type="PROPER_NOUN",
                priority=5,
            )

            generate_pages(
                presentation,
                [1],
                root / "audio",
                client,
                Settings(sentence_pause=0, paragraph_pause=0),
                pronunciation_dictionary=PronunciationDictionary(
                    (entry, unconfirmed_entry)
                ),
            )

            self.assertEqual(
                [call.args[0] for call in client.synthesize.call_args_list],
                ["アランチューリングです。", "みかくていご。"],
            )

    def test_generation_cli_uses_standard_dictionary_by_default_and_can_disable(self) -> None:
        parser = build_generate_parser()

        args = parser.parse_args(["lecture.pptx"])
        self.assertEqual(
            args.pronunciation_dictionary,
            Path(__file__).parents[1] / "dictionaries" / "common.json",
        )
        self.assertFalse(args.no_pronunciation_dictionary)

        disabled = parser.parse_args(
            ["lecture.pptx", "--no-pronunciation-dictionary"]
        )
        self.assertTrue(disabled.no_pronunciation_dictionary)

        with self.assertRaises(SystemExit):
            parser.parse_args(
                [
                    "lecture.pptx",
                    "--pronunciation-dictionary",
                    "custom.json",
                    "--no-pronunciation-dictionary",
                ]
            )


class PowerPointEmbeddingTests(unittest.TestCase):
    def test_slide_transition_updates_compatibility_branches(self) -> None:
        mc_ns = "http://schemas.openxmlformats.org/markup-compatibility/2006"
        root = etree.Element(
            f"{{{P_NS}}}sld",
            nsmap={"p": P_NS, "mc": mc_ns, "p14": P14_NS},
        )
        direct = etree.SubElement(
            root, f"{{{P_NS}}}transition", advClick="0", advTm="10000"
        )
        alternate = etree.SubElement(root, f"{{{mc_ns}}}AlternateContent")
        choice = etree.SubElement(
            alternate, f"{{{mc_ns}}}Choice", Requires="p14"
        )
        fallback = etree.SubElement(alternate, f"{{{mc_ns}}}Fallback")
        choice_transition = etree.SubElement(
            choice, f"{{{P_NS}}}transition", advClick="0", advTm="52000"
        )
        fallback_transition = etree.SubElement(
            fallback, f"{{{P_NS}}}transition", advClick="0", advTm="52000"
        )

        _set_slide_transition(root, 72939)

        for transition in (direct, choice_transition, fallback_transition):
            self.assertEqual(transition.get("advClick"), "1")
            self.assertEqual(transition.get("advTm"), "72939")

    def test_embedding_is_internal_and_repeatable(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            pptx = _presentation_with_notes(
                root / "lecture.pptx", ["一枚目の台本。", "二枚目の台本。"]
            )
            audio_dir = root / "audio" / pptx.stem
            audio_dir.mkdir(parents=True)
            (audio_dir / "slide_001.wav").write_bytes(_wav_bytes(1.0))
            (audio_dir / "slide_002.wav").write_bytes(_wav_bytes(0.5))
            first_output = root / "lecture_audio.pptx"
            second_output = root / "lecture_audio_updated.pptx"

            original_parts: dict[str, bytes]
            with ZipFile(pptx) as archive:
                original_parts = {
                    name: archive.read(name) for name in archive.namelist()
                }

            timings = embed_presentation(
                pptx, audio_dir, first_output, 0.75, "VOICEVOX:四国めたん"
            )
            self.assertEqual(timings[0], (1, 1.0, 1750))
            with ZipFile(first_output) as archive:
                self.assertIsNone(archive.testzip())
                content_types = etree.fromstring(
                    archive.read("[Content_Types].xml")
                )
                default_tag = f"{{{CONTENT_TYPES_NS}}}Default"
                override_tag = f"{{{CONTENT_TYPES_NS}}}Override"
                first_override = next(
                    (
                        index
                        for index, item in enumerate(content_types)
                        if item.tag == override_tag
                    ),
                    len(content_types),
                )
                self.assertFalse(
                    any(
                        item.tag == default_tag
                        for item in list(content_types)[first_override:]
                    )
                )
                wav_types = [
                    item.get("ContentType")
                    for item in content_types.findall(default_tag)
                    if item.get("Extension", "").casefold() == "wav"
                ]
                self.assertEqual(wav_types, ["audio/x-wav"])
                for name, contents in original_parts.items():
                    if name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                        continue
                    if name.startswith("ppt/slides/_rels/slide") and name.endswith(".rels"):
                        continue
                    if name == "[Content_Types].xml":
                        continue
                    self.assertEqual(archive.read(name), contents, name)

                slide_xml = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
                transition = slide_xml.find(f"{{{P_NS}}}transition")
                self.assertEqual(transition.get("advTm"), "1750")
                self.assertEqual(transition.get("advClick"), "1")
                shapes = slide_xml.xpath(
                    ".//p:pic[p:nvPicPr/p:cNvPr[starts-with(@name, $prefix)]]",
                    namespaces={"p": P_NS},
                    prefix=SHAPE_NAME_PREFIX,
                )
                self.assertEqual(len(shapes), 1)
                hyperlink = shapes[0].find(f".//{{{A_NS}}}hlinkClick")
                self.assertIsNotNone(hyperlink)
                self.assertEqual(hyperlink.get("action"), "ppaction://media")
                self.assertEqual(hyperlink.get(f"{{{R_NS}}}id"), "")
                audio_relationship_ids = slide_xml.xpath(
                    ".//a:audioFile/@r:link",
                    namespaces={"a": A_NS, "r": R_NS},
                )
                self.assertEqual(len(audio_relationship_ids), 1)
                embedded_media = slide_xml.xpath(
                    ".//p:nvPr/p:extLst/p:ext[@uri=$extension_uri]/p14:media/@r:embed",
                    namespaces={
                        "p": P_NS,
                        "p14": P14_NS,
                        "r": R_NS,
                    },
                    extension_uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}",
                )
                self.assertEqual(len(embedded_media), 1)
                relationships = etree.fromstring(
                    archive.read("ppt/slides/_rels/slide1.xml.rels")
                )
                relationship_by_id = {
                    item.get("Id"): item
                    for item in relationships
                }
                audio_relationship = relationship_by_id[
                    audio_relationship_ids[0]
                ]
                media_relationship = relationship_by_id[embedded_media[0]]
                self.assertTrue(audio_relationship.get("Type").endswith("/audio"))
                self.assertEqual(media_relationship.get("Type"), REL_MEDIA)
                self.assertEqual(
                    audio_relationship.get("Target"),
                    media_relationship.get("Target"),
                )
                self.assertNotEqual(audio_relationship.get("TargetMode"), "External")
                self.assertNotEqual(media_relationship.get("TargetMode"), "External")
                audio_part = "ppt/media/slidenarrator_audio_slide_001.wav"
                self.assertEqual(
                    archive.read(audio_part),
                    (audio_dir / "slide_001.wav").read_bytes(),
                )

                namespaces = {"p": P_NS}
                root_children = slide_xml.xpath(
                    "./p:timing/p:tnLst/p:par/p:cTn[@nodeType='tmRoot']/p:childTnLst",
                    namespaces=namespaces,
                )[0]
                self.assertEqual(
                    [item.tag.rsplit("}", 1)[-1] for item in root_children],
                    ["seq", "audio"],
                )
                sequence = root_children.find(f"{{{P_NS}}}seq")
                self.assertEqual(sequence.get("concurrent"), "1")
                self.assertEqual(sequence.get("nextAc"), "seek")
                main_sequence = sequence.xpath(
                    "./p:cTn[@nodeType='mainSeq']", namespaces=namespaces
                )[0]
                play_command = main_sequence.xpath(
                    ".//p:cmd[@cmd='playFrom(0.0)']", namespaces=namespaces
                )[0]
                behavior_timing = play_command.xpath(
                    "./p:cBhvr/p:cTn", namespaces=namespaces
                )[0]
                self.assertEqual(behavior_timing.get("dur"), "1000")
                shape_id = shapes[0].xpath(
                    "./p:nvPicPr/p:cNvPr/@id", namespaces=namespaces
                )[0]
                play_target = play_command.xpath(
                    "./p:cBhvr/p:tgtEl/p:spTgt/@spid",
                    namespaces=namespaces,
                )[0]
                self.assertEqual(play_target, shape_id)
                audio_nodes = slide_xml.xpath(
                    ".//p:audio", namespaces=namespaces
                )
                self.assertEqual(len(audio_nodes), 1)
                self.assertIsNone(audio_nodes[0].find(f"{{{P_NS}}}srcMedia"))
                media_node = audio_nodes[0].find(f"{{{P_NS}}}cMediaNode")
                self.assertEqual(media_node.get("vol"), "80000")
                self.assertEqual(media_node.get("showWhenStopped"), "0")
                self.assertEqual(
                    media_node.find(f"{{{P_NS}}}cTn").get("display"), "0"
                )
                stop_condition = media_node.xpath(
                    "./p:cTn/p:endCondLst/p:cond", namespaces=namespaces
                )[0]
                self.assertEqual(stop_condition.get("evt"), "onStopAudio")
                self.assertEqual(
                    media_node.xpath(
                        "./p:tgtEl/p:spTgt/@spid", namespaces=namespaces
                    ),
                    [shape_id],
                )

            (audio_dir / "slide_001.wav").write_bytes(_wav_bytes(2.0))
            embed_presentation(
                first_output,
                audio_dir,
                second_output,
                0.75,
                "VOICEVOX:四国めたん",
            )
            embedded = Presentation(second_output)
            self.assertEqual(len(embedded.slides), 2)
            self.assertEqual(
                embedded.slides[0].notes_slide.notes_text_frame.text,
                Presentation(pptx).slides[0].notes_slide.notes_text_frame.text,
            )
            with ZipFile(second_output) as archive:
                slide_xml = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
                credits = slide_xml.xpath(
                    ".//p:sp[.//a:t[starts-with(., 'VOICEVOX:')]]//a:t/text()",
                    namespaces={"p": P_NS, "a": A_NS},
                )
                self.assertEqual(credits, ["VOICEVOX:四国めたん"])
                transition = slide_xml.find(f"{{{P_NS}}}transition")
                self.assertEqual(transition.get("advTm"), "2750")
                self.assertEqual(
                    len(
                        slide_xml.xpath(
                            ".//p:audio",
                            namespaces={"p": P_NS},
                        )
                    ),
                    1,
                )
                commands = slide_xml.xpath(
                    ".//p:cmd[@cmd='playFrom(0.0)']",
                    namespaces={"p": P_NS},
                )
                self.assertEqual(len(commands), 1)
                self.assertEqual(
                    commands[0].xpath(
                        "./p:cBhvr/p:cTn/@dur",
                        namespaces={"p": P_NS},
                    ),
                    ["2000"],
                )
                shapes = slide_xml.xpath(
                    ".//p:pic[p:nvPicPr/p:cNvPr[starts-with(@name, $prefix)]]",
                    namespaces={"p": P_NS},
                    prefix=SHAPE_NAME_PREFIX,
                )
                self.assertEqual(len(shapes), 1)
                self.assertEqual(
                    sum(
                        name.startswith("ppt/media/slidenarrator_audio_slide_")
                        for name in archive.namelist()
                    ),
                    2,
                )
            self.assertAlmostEqual(read_wav_duration(audio_dir / "slide_001.wav"), 2.0)

    def test_existing_voice_credit_is_updated_without_adding_a_duplicate(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            pptx = _presentation_with_notes(root / "lecture.pptx", ["台本です。"])
            presentation = Presentation(pptx)
            cover = presentation.slides[0]
            cover.shapes.add_textbox(100000, 100000, 3000000, 300000).text = (
                "VOICEVOX:以前の話者"
            )
            presentation.save(pptx)
            audio_dir = root / "audio"
            audio_dir.mkdir()
            (audio_dir / "slide_001.wav").write_bytes(_wav_bytes(1.0))
            output = root / "lecture_audio.pptx"

            embed_presentation(
                pptx,
                audio_dir,
                output,
                0.5,
                "VOICEVOX:新しい話者",
            )

            slide = Presentation(output).slides[0]
            credits = [
                shape.text
                for shape in slide.shapes
                if shape.has_text_frame and shape.text.startswith("VOICEVOX:")
            ]
            self.assertEqual(credits, ["VOICEVOX:新しい話者"])

    def test_slide_transition_is_audio_duration_plus_slide_pause(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            pptx = _presentation_with_notes(
                root / "lecture.pptx", ["一枚目。", "二枚目。"]
            )
            audio_dir = root / "audio"
            audio_dir.mkdir()
            (audio_dir / "slide_001.wav").write_bytes(_wav_bytes(1.0))
            (audio_dir / "slide_002.wav").write_bytes(_wav_bytes(0.5))
            output = root / "lecture_audio.pptx"

            timings = embed_presentation(
                pptx, audio_dir, output, 1.0, "VOICEVOX:四国めたん"
            )

            self.assertEqual(timings, [(1, 1.0, 2000), (2, 0.5, 1500)])
            with ZipFile(output) as archive:
                slide_xml = etree.fromstring(archive.read("ppt/slides/slide2.xml"))
                transition = slide_xml.find(f"{{{P_NS}}}transition")
                self.assertEqual(transition.get("advTm"), "1500")


if __name__ == "__main__":
    unittest.main()
