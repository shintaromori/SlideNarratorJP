from __future__ import annotations

import argparse
import math
import posixpath
import tempfile
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from pptx import Presentation

from .core import (
    audio_directory_for,
    get_notes_text,
    load_settings,
    project_root,
    read_wav_duration,
    slide_audio_path,
)
from .tts import VoicevoxEngine


P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

REL_AUDIO = f"{R_NS}/audio"
REL_IMAGE = f"{R_NS}/image"
REL_MEDIA = "http://schemas.microsoft.com/office/2007/relationships/media"
REL_PRES_PROPS = f"{R_NS}/presProps"
PRES_PROPS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"
)

P14_MEDIA_EXT_URI = "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"
NS = {"a": A_NS, "p": P_NS, "r": R_NS}
SHAPE_NAME_PREFIX = "SlideNarrator Audio "
VOICE_CREDIT_PREFIX = "VOICEVOX:"
VOICE_CREDIT_SHAPE_NAME = "SlideNarrator Voice Credit"
EMU_PER_INCH = 914400
TRANSPARENT_PNG = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
    b"\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\x0bIDAT\x08\xd7c"
    b"\x00\x01\x00\x00\x05\x00\x01\xa5\xf6E@\x00\x00\x00\x00IEND\xaeB`\x82"
)


@dataclass(frozen=True)
class SlideAudio:
    page: int
    part: str
    path: Path
    duration: float


def _qn(namespace: str, local_name: str) -> str:
    return f"{{{namespace}}}{local_name}"


def _serialize_xml(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _slide_part_paths(archive: ZipFile) -> list[str]:
    names = set(archive.namelist())
    presentation_path = "ppt/presentation.xml"
    relationships_path = "ppt/_rels/presentation.xml.rels"
    presentation = etree.fromstring(archive.read(presentation_path))
    relationships = etree.fromstring(archive.read(relationships_path))
    relationship_targets = {
        relationship.get("Id"): relationship
        for relationship in relationships.findall(_qn(PACKAGE_REL_NS, "Relationship"))
    }
    slide_list = presentation.find(_qn(P_NS, "sldIdLst"))
    if slide_list is None:
        raise ValueError("PowerPoint package does not contain a slide list.")

    parts: list[str] = []
    for slide_id in slide_list.findall(_qn(P_NS, "sldId")):
        relationship_id = slide_id.get(_qn(R_NS, "id"))
        relationship = relationship_targets.get(relationship_id)
        if relationship is None or relationship.get("TargetMode") == "External":
            raise ValueError("A slide relationship is missing or external.")
        target = relationship.get("Target")
        if not target:
            raise ValueError("A slide relationship has no target.")
        part = (
            target.lstrip("/")
            if target.startswith("/")
            else posixpath.normpath(posixpath.join("ppt", target))
        )
        if part not in names:
            raise ValueError(f"Slide part is missing from the package: {part}")
        parts.append(part)
    return parts


def _relationships_part(slide_part: str) -> str:
    directory, filename = posixpath.split(slide_part)
    return posixpath.join(directory, "_rels", f"{filename}.rels")


def _resolve_relationship_target(slide_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(slide_part), target))


def _presentation_properties_part(archive: ZipFile) -> str | None:
    presentation_part = "ppt/presentation.xml"
    relationships = etree.fromstring(
        archive.read(_relationships_part(presentation_part))
    )
    matching = [
        item
        for item in relationships.findall(_qn(PACKAGE_REL_NS, "Relationship"))
        if item.get("Type") == REL_PRES_PROPS
    ]
    if len(matching) > 1:
        raise ValueError("PowerPoint contains multiple presentation properties relationships.")
    if not matching:
        return None
    relationship = matching[0]
    target = relationship.get("Target")
    if relationship.get("TargetMode") == "External" or not target:
        raise ValueError("PowerPoint presentation properties relationship is invalid.")
    part = _resolve_relationship_target(presentation_part, target)
    if part not in archive.namelist():
        raise ValueError(f"PowerPoint presentation properties part is missing: {part}")
    return part


def _read_presentation_properties(
    archive: ZipFile, properties_part: str
) -> etree._Element:
    try:
        properties = etree.fromstring(archive.read(properties_part))
    except etree.XMLSyntaxError as exc:
        raise ValueError(
            f"PowerPoint presentation properties XML is invalid: {properties_part}"
        ) from exc
    if properties.tag != _qn(P_NS, "presentationPr"):
        raise ValueError("PowerPoint presentation properties have an invalid root.")
    return properties


def _new_relationship_id(relationships: etree._Element, base: str) -> str:
    used = {
        relationship.get("Id")
        for relationship in relationships.findall(_qn(PACKAGE_REL_NS, "Relationship"))
    }
    candidate = base
    suffix = 2
    while candidate in used:
        candidate = f"{base}_{suffix}"
        suffix += 1
    return candidate


def _shape_relationship_ids(shape: etree._Element) -> set[str]:
    return {
        value
        for element in shape.iter()
        for attribute, value in element.attrib.items()
        if attribute.startswith(f"{{{R_NS}}}")
        and value
    }


def _remove_timing_audio(slide_root: etree._Element, shape_id: str) -> set[str]:
    relationship_ids: set[str] = set()
    matching_sequence_items = slide_root.xpath(
        ".//p:seq/p:cTn[@nodeType='mainSeq']/p:childTnLst/p:par"
        "[.//p:cmd[.//p:spTgt[@spid=$shape_id]]]",
        namespaces=NS,
        shape_id=shape_id,
    )
    for item in matching_sequence_items:
        parent = item.getparent()
        if parent is not None:
            parent.remove(item)

    matching_audio = slide_root.xpath(
        ".//p:audio[.//p:spTgt[@spid=$shape_id]]",
        namespaces=NS,
        shape_id=shape_id,
    )
    for audio in matching_audio:
        relationship_ids.update(_shape_relationship_ids(audio))
        parent = audio.getparent()
        if parent is None:
            continue
        parent.remove(audio)
        current = parent
        while current.tag == _qn(P_NS, "childTnLst") and len(current) == 0:
            timing_node = current.getparent()
            time_container = timing_node.getparent() if timing_node is not None else None
            if (
                time_container is None
                or time_container.tag != _qn(P_NS, "par")
                or time_container.getparent() is None
                or time_container.getparent().tag != _qn(P_NS, "childTnLst")
            ):
                break
            owner = time_container.getparent()
            owner.remove(time_container)
            current = owner
    return relationship_ids


def _remove_previous_voice_maker_shapes(
    slide_root: etree._Element,
    relationships: etree._Element,
    slide_part: str,
    page: int,
) -> tuple[set[str], list[str]]:
    sp_tree = slide_root.find(".//p:spTree", namespaces=NS)
    if sp_tree is None:
        raise ValueError(f"Slide has no shape tree: {slide_part}")
    shape_name = f"{SHAPE_NAME_PREFIX}{page:03d}"
    names = sp_tree.xpath(
        "./p:pic[p:nvPicPr/p:cNvPr/@name=$shape_name]",
        namespaces=NS,
        shape_name=shape_name,
    )
    relationship_ids: set[str] = set()
    media_parts: list[str] = []
    relationship_by_id = {
        relationship.get("Id"): relationship
        for relationship in relationships.findall(_qn(PACKAGE_REL_NS, "Relationship"))
    }
    for shape in names:
        cnv_pr = shape.find(".//p:cNvPr", namespaces=NS)
        shape_id = cnv_pr.get("id") if cnv_pr is not None else None
        if shape_id is None:
            raise ValueError(f"SlideNarrator audio shape has no ID on slide {page}.")
        relationship_ids.update(_shape_relationship_ids(shape))
        relationship_ids.update(_remove_timing_audio(slide_root, shape_id))
        sp_tree.remove(shape)

    for relationship_id in relationship_ids:
        relationship = relationship_by_id.get(relationship_id)
        if relationship is None:
            continue
        relationship_type = relationship.get("Type", "")
        target = relationship.get("Target", "")
        if relationship_type in {REL_AUDIO, REL_MEDIA} and target:
            media_parts.append(_resolve_relationship_target(slide_part, target))

    used_relationship_ids = {
        value
        for element in slide_root.iter()
        for attribute, value in element.attrib.items()
        if attribute.startswith(f"{{{R_NS}}}")
    }
    for relationship in list(relationships.findall(_qn(PACKAGE_REL_NS, "Relationship"))):
        relationship_id = relationship.get("Id")
        if relationship_id in relationship_ids and relationship_id not in used_relationship_ids:
            relationships.remove(relationship)
    return relationship_ids, media_parts


def _ensure_audio_shape(
    slide_root: etree._Element,
    page: int,
    audio_relationship_id: str,
    media_relationship_id: str,
    image_relationship_id: str,
) -> int:
    sp_tree = slide_root.find(".//p:spTree", namespaces=NS)
    if sp_tree is None:
        raise ValueError("Slide has no shape tree.")
    shape_ids = [
        int(value)
        for value in slide_root.xpath(".//p:cNvPr/@id", namespaces=NS)
        if value.isdigit()
    ]
    shape_id = max(shape_ids, default=0) + 1

    picture = etree.SubElement(sp_tree, _qn(P_NS, "pic"))
    nonvisual = etree.SubElement(picture, _qn(P_NS, "nvPicPr"))
    nonvisual_shape = etree.SubElement(
        nonvisual,
        _qn(P_NS, "cNvPr"),
        id=str(shape_id),
        name=f"{SHAPE_NAME_PREFIX}{page:03d}",
        descr="Embedded slide narration",
    )
    hyperlink = etree.SubElement(nonvisual_shape, _qn(A_NS, "hlinkClick"))
    hyperlink.set(_qn(R_NS, "id"), "")
    hyperlink.set("action", "ppaction://media")
    picture_properties = etree.SubElement(nonvisual, _qn(P_NS, "cNvPicPr"))
    etree.SubElement(
        picture_properties,
        _qn(A_NS, "picLocks"),
        noGrp="1",
        noChangeAspect="1",
    )
    nonvisual_properties = etree.SubElement(nonvisual, _qn(P_NS, "nvPr"))
    audio_file = etree.SubElement(nonvisual_properties, _qn(A_NS, "audioFile"))
    audio_file.set(_qn(R_NS, "link"), audio_relationship_id)
    extensions = etree.SubElement(nonvisual_properties, _qn(P_NS, "extLst"))
    media_extension = etree.SubElement(
        extensions, _qn(P_NS, "ext"), uri=P14_MEDIA_EXT_URI
    )
    media = etree.SubElement(
        media_extension, _qn(P14_NS, "media"), nsmap={"p14": P14_NS}
    )
    media.set(_qn(R_NS, "embed"), media_relationship_id)

    picture_fill = etree.SubElement(picture, _qn(P_NS, "blipFill"))
    blip = etree.SubElement(picture_fill, _qn(A_NS, "blip"))
    blip.set(_qn(R_NS, "embed"), image_relationship_id)
    stretch = etree.SubElement(picture_fill, _qn(A_NS, "stretch"))
    etree.SubElement(stretch, _qn(A_NS, "fillRect"))

    shape_properties = etree.SubElement(picture, _qn(P_NS, "spPr"))
    transform = etree.SubElement(shape_properties, _qn(A_NS, "xfrm"))
    etree.SubElement(transform, _qn(A_NS, "off"), x="0", y="0")
    etree.SubElement(transform, _qn(A_NS, "ext"), cx="812800", cy="812800")
    geometry = etree.SubElement(shape_properties, _qn(A_NS, "prstGeom"), prst="rect")
    etree.SubElement(geometry, _qn(A_NS, "avLst"))
    return shape_id


def _shape_bounds(shape: etree._Element) -> tuple[int, int, int, int] | None:
    transform = shape.find(f"{_qn(P_NS, 'spPr')}/{_qn(A_NS, 'xfrm')}")
    if transform is None:
        transform = shape.find(f"{_qn(P_NS, 'grpSpPr')}/{_qn(A_NS, 'xfrm')}")
    if transform is None:
        transform = shape.find(_qn(P_NS, "xfrm"))
    if transform is None:
        return None
    offset = transform.find(_qn(A_NS, "off"))
    extent = transform.find(_qn(A_NS, "ext"))
    if offset is None or extent is None:
        return None
    try:
        left, top = int(offset.get("x", "")), int(offset.get("y", ""))
        width, height = int(extent.get("cx", "")), int(extent.get("cy", ""))
    except ValueError:
        return None
    return left, top, width, height


def _add_voice_credit_shape(
    slide_root: etree._Element,
    credit_text: str,
    slide_width: int,
    slide_height: int,
) -> None:
    sp_tree = slide_root.find(".//p:spTree", namespaces=NS)
    if sp_tree is None:
        raise ValueError("表紙に図形ツリーがありません。")

    shape_ids = [
        int(value)
        for value in slide_root.xpath(".//p:cNvPr/@id", namespaces=NS)
        if value.isdigit()
    ]
    shape_id = max(shape_ids, default=0) + 1
    estimated_width_inches = max(
        3.0,
        sum(0.17 if ord(character) > 0x3000 else 0.1 for character in credit_text)
        + 0.4,
    )
    width = min(
        round(EMU_PER_INCH * estimated_width_inches),
        slide_width - EMU_PER_INCH // 2,
    )
    height = round(EMU_PER_INCH * 0.38)
    margin = round(EMU_PER_INCH * 0.12)
    if width <= 0 or slide_height < height + 2 * margin:
        raise ValueError("表紙にVOICEVOXクレジットを配置できる大きさがありません。")

    candidates = [
        (margin, slide_height - height - margin),
        (slide_width - width - margin, slide_height - height - margin),
        (margin, margin),
        (slide_width - width - margin, margin),
    ]
    obstacles: list[tuple[int, int, int, int]] = []
    for shape in sp_tree:
        if shape.tag not in {
            _qn(P_NS, "sp"),
            _qn(P_NS, "pic"),
            _qn(P_NS, "graphicFrame"),
            _qn(P_NS, "grpSp"),
            _qn(P_NS, "cxnSp"),
        }:
            continue
        name = shape.xpath("string(.//p:cNvPr/@name)", namespaces=NS)
        if name.startswith(SHAPE_NAME_PREFIX) or name == VOICE_CREDIT_SHAPE_NAME:
            continue
        bounds = _shape_bounds(shape)
        if bounds is None:
            continue
        left, top, shape_width, shape_height = bounds
        if (
            shape.tag == _qn(P_NS, "pic")
            and shape_width >= slide_width * 0.95
            and shape_height >= slide_height * 0.95
        ):
            continue
        obstacles.append(bounds)

    location = next(
        (
            (left, top)
            for left, top in candidates
            if left >= 0
            and top >= 0
            and left + width <= slide_width
            and top + height <= slide_height
            and all(
                left + width <= obstacle_left
                or obstacle_left + obstacle_width <= left
                or top + height <= obstacle_top
                or obstacle_top + obstacle_height <= top
                for obstacle_left, obstacle_top, obstacle_width, obstacle_height in obstacles
            )
        ),
        None,
    )
    if location is None:
        raise ValueError(
            "表紙に既存内容と重ならないVOICEVOXクレジットの配置位置がありません。"
        )

    left, top = location
    shape = etree.SubElement(sp_tree, _qn(P_NS, "sp"))
    nonvisual = etree.SubElement(shape, _qn(P_NS, "nvSpPr"))
    etree.SubElement(
        nonvisual,
        _qn(P_NS, "cNvPr"),
        id=str(shape_id),
        name=VOICE_CREDIT_SHAPE_NAME,
    )
    etree.SubElement(nonvisual, _qn(P_NS, "cNvSpPr"), txBox="1")
    etree.SubElement(nonvisual, _qn(P_NS, "nvPr"))

    properties = etree.SubElement(shape, _qn(P_NS, "spPr"))
    transform = etree.SubElement(properties, _qn(A_NS, "xfrm"))
    etree.SubElement(transform, _qn(A_NS, "off"), x=str(left), y=str(top))
    etree.SubElement(transform, _qn(A_NS, "ext"), cx=str(width), cy=str(height))
    geometry = etree.SubElement(
        properties, _qn(A_NS, "prstGeom"), prst="roundRect"
    )
    etree.SubElement(geometry, _qn(A_NS, "avLst"))
    fill = etree.SubElement(properties, _qn(A_NS, "solidFill"))
    etree.SubElement(fill, _qn(A_NS, "srgbClr"), val="14283D")
    line = etree.SubElement(properties, _qn(A_NS, "ln"), w="0")
    etree.SubElement(line, _qn(A_NS, "noFill"))

    text_body = etree.SubElement(shape, _qn(P_NS, "txBody"))
    etree.SubElement(
        text_body,
        _qn(A_NS, "bodyPr"),
        wrap="none",
        anchor="ctr",
        lIns=str(round(EMU_PER_INCH * 0.12)),
        rIns=str(round(EMU_PER_INCH * 0.12)),
        tIns="0",
        bIns="0",
    )
    etree.SubElement(text_body, _qn(A_NS, "lstStyle"))
    paragraph = etree.SubElement(text_body, _qn(A_NS, "p"))
    paragraph_properties = etree.SubElement(paragraph, _qn(A_NS, "pPr"))
    etree.SubElement(paragraph_properties, _qn(A_NS, "buNone"))
    run = etree.SubElement(paragraph, _qn(A_NS, "r"))
    run_properties = etree.SubElement(
        run, _qn(A_NS, "rPr"), lang="ja-JP", sz="1200", b="1"
    )
    text_fill = etree.SubElement(run_properties, _qn(A_NS, "solidFill"))
    etree.SubElement(text_fill, _qn(A_NS, "srgbClr"), val="FFFFFF")
    etree.SubElement(run_properties, _qn(A_NS, "latin"), typeface="Arial")
    etree.SubElement(run_properties, _qn(A_NS, "ea"), typeface="Yu Gothic")
    etree.SubElement(run, _qn(A_NS, "t")).text = credit_text
    etree.SubElement(paragraph, _qn(A_NS, "endParaRPr"), lang="ja-JP", sz="1200")


def _ensure_voice_credit(
    slide_root: etree._Element,
    credit_text: str,
    slide_width: int,
    slide_height: int,
) -> None:
    if (
        not credit_text.startswith(VOICE_CREDIT_PREFIX)
        or not credit_text[len(VOICE_CREDIT_PREFIX) :].strip()
    ):
        raise ValueError("話者クレジットは「VOICEVOX:<話者名>」で指定してください。")

    sp_tree = slide_root.find(".//p:spTree", namespaces=NS)
    if sp_tree is None:
        raise ValueError("表紙に図形ツリーがありません。")
    credit_shapes: list[tuple[etree._Element, str]] = []
    for shape in sp_tree:
        if shape.tag != _qn(P_NS, "sp"):
            continue
        text = "".join(shape.xpath(".//a:t/text()", namespaces=NS)).strip()
        if text.startswith(VOICE_CREDIT_PREFIX):
            credit_shapes.append((shape, text))

    matching = [shape for shape, text in credit_shapes if text == credit_text]
    if matching:
        keep = matching[0]
        for shape, text in credit_shapes:
            if shape is not keep:
                if len(shape.xpath(".//a:t", namespaces=NS)) != 1:
                    raise ValueError(
                        "複数のVOICEVOXクレジットを安全に整理できないため、表紙を変更しません。"
                    )
                sp_tree.remove(shape)
        return

    for shape, text in credit_shapes:
        if len(shape.xpath(".//a:t", namespaces=NS)) != 1:
            raise ValueError(
                "既存のVOICEVOXクレジットを安全に更新できないため、表紙を変更しません。"
            )
        if text.startswith(VOICE_CREDIT_PREFIX):
            sp_tree.remove(shape)
    _add_voice_credit_shape(slide_root, credit_text, slide_width, slide_height)


def _next_timing_id(slide_root: etree._Element) -> int:
    ids = [
        int(value)
        for value in slide_root.xpath(".//p:cTn/@id", namespaces=NS)
        if value.isdigit()
    ]
    return max(ids, default=0) + 1


def _append_audio_timing(
    slide_root: etree._Element, shape_id: int, audio_duration_ms: int
) -> None:
    timing = slide_root.find(_qn(P_NS, "timing"))
    if timing is None:
        timing = etree.Element(_qn(P_NS, "timing"))
        ext_list = slide_root.find(_qn(P_NS, "extLst"))
        if ext_list is None:
            slide_root.append(timing)
        else:
            slide_root.insert(slide_root.index(ext_list), timing)
    timing_list = timing.find(_qn(P_NS, "tnLst"))
    if timing_list is None:
        timing_list = etree.Element(_qn(P_NS, "tnLst"))
        timing.insert(0, timing_list)

    root_time_node = slide_root.xpath(
        ".//p:timing/p:tnLst//p:cTn[@nodeType='tmRoot']",
        namespaces=NS,
    )
    if len(root_time_node) > 1:
        raise ValueError("スライドに複数のルートタイミングノードがあります。")
    if root_time_node:
        root_ctn = root_time_node[0]
        root_child_list = root_ctn.find(_qn(P_NS, "childTnLst"))
        if root_child_list is None:
            root_child_list = etree.SubElement(root_ctn, _qn(P_NS, "childTnLst"))
    else:
        if len(timing_list):
            raise ValueError(
                "既存のPowerPointタイミング構造を安全に拡張できません。"
            )
        root_par = etree.SubElement(timing_list, _qn(P_NS, "par"))
        next_id = _next_timing_id(slide_root)
        root_ctn = etree.SubElement(
            root_par,
            _qn(P_NS, "cTn"),
            id=str(next_id),
            dur="indefinite",
            restart="never",
            nodeType="tmRoot",
        )
        root_child_list = etree.SubElement(root_ctn, _qn(P_NS, "childTnLst"))

    sequence = root_child_list.find(_qn(P_NS, "seq"))
    if sequence is None:
        sequence = etree.Element(
            _qn(P_NS, "seq"), concurrent="1", nextAc="seek"
        )
        root_child_list.insert(0, sequence)
    else:
        if sequence.get("concurrent") is None:
            sequence.set("concurrent", "1")
        if sequence.get("nextAc") is None:
            sequence.set("nextAc", "seek")

    main_sequence_nodes = sequence.findall(_qn(P_NS, "cTn"))
    main_sequence = next(
        (node for node in main_sequence_nodes if node.get("nodeType") == "mainSeq"),
        None,
    )
    if main_sequence is None:
        main_sequence = etree.Element(
            _qn(P_NS, "cTn"),
            id=str(_next_timing_id(slide_root)),
            dur="indefinite",
            nodeType="mainSeq",
        )
        sequence.insert(0, main_sequence)
    elif main_sequence.get("id") is None:
        main_sequence.set("id", str(_next_timing_id(slide_root)))

    main_sequence_id = main_sequence.get("id")
    main_sequence_children = main_sequence.find(_qn(P_NS, "childTnLst"))
    if main_sequence_children is None:
        main_sequence_children = etree.Element(_qn(P_NS, "childTnLst"))
        extension_list = main_sequence.find(_qn(P_NS, "extLst"))
        insertion_index = (
            main_sequence.index(extension_list)
            if extension_list is not None
            else len(main_sequence)
        )
        main_sequence.insert(insertion_index, main_sequence_children)

    for condition_name, event_name in (
        ("prevCondLst", "onPrev"),
        ("nextCondLst", "onNext"),
    ):
        if sequence.find(_qn(P_NS, condition_name)) is not None:
            continue
        conditions = etree.Element(_qn(P_NS, condition_name))
        condition = etree.SubElement(
            conditions, _qn(P_NS, "cond"), evt=event_name, delay="0"
        )
        target = etree.SubElement(condition, _qn(P_NS, "tgtEl"))
        etree.SubElement(target, _qn(P_NS, "sldTgt"))
        if condition_name == "prevCondLst":
            next_conditions = sequence.find(_qn(P_NS, "nextCondLst"))
            insertion_index = (
                sequence.index(next_conditions)
                if next_conditions is not None
                else len(sequence)
            )
        else:
            extension_list = sequence.find(_qn(P_NS, "extLst"))
            insertion_index = (
                sequence.index(extension_list)
                if extension_list is not None
                else len(sequence)
            )
        sequence.insert(insertion_index, conditions)

    first_id = _next_timing_id(slide_root)
    outer_par = etree.SubElement(main_sequence_children, _qn(P_NS, "par"))
    outer_ctn = etree.SubElement(
        outer_par, _qn(P_NS, "cTn"), id=str(first_id), fill="hold"
    )
    outer_conditions = etree.SubElement(outer_ctn, _qn(P_NS, "stCondLst"))
    etree.SubElement(
        outer_conditions, _qn(P_NS, "cond"), delay="indefinite"
    )
    begin_condition = etree.SubElement(
        outer_conditions,
        _qn(P_NS, "cond"),
        evt="onBegin",
        delay="0",
    )
    etree.SubElement(begin_condition, _qn(P_NS, "tn"), val=main_sequence_id)
    outer_children = etree.SubElement(outer_ctn, _qn(P_NS, "childTnLst"))

    inner_par = etree.SubElement(outer_children, _qn(P_NS, "par"))
    inner_ctn = etree.SubElement(
        inner_par, _qn(P_NS, "cTn"), id=str(first_id + 1), fill="hold"
    )
    inner_conditions = etree.SubElement(inner_ctn, _qn(P_NS, "stCondLst"))
    etree.SubElement(inner_conditions, _qn(P_NS, "cond"), delay="0")
    inner_children = etree.SubElement(inner_ctn, _qn(P_NS, "childTnLst"))

    effect_par = etree.SubElement(inner_children, _qn(P_NS, "par"))
    effect_ctn = etree.SubElement(
        effect_par,
        _qn(P_NS, "cTn"),
        id=str(first_id + 2),
        presetID="1",
        presetClass="mediacall",
        presetSubtype="0",
        fill="hold",
        nodeType="afterEffect",
    )
    effect_conditions = etree.SubElement(effect_ctn, _qn(P_NS, "stCondLst"))
    etree.SubElement(effect_conditions, _qn(P_NS, "cond"), delay="0")
    effect_children = etree.SubElement(effect_ctn, _qn(P_NS, "childTnLst"))
    command = etree.SubElement(
        effect_children, _qn(P_NS, "cmd"), type="call", cmd="playFrom(0.0)"
    )
    behavior = etree.SubElement(command, _qn(P_NS, "cBhvr"))
    behavior_ctn = etree.SubElement(
        behavior,
        _qn(P_NS, "cTn"),
        id=str(first_id + 3),
        dur=str(audio_duration_ms),
        fill="hold",
    )
    behavior_target = etree.SubElement(behavior, _qn(P_NS, "tgtEl"))
    etree.SubElement(behavior_target, _qn(P_NS, "spTgt"), spid=str(shape_id))

    audio = etree.SubElement(root_child_list, _qn(P_NS, "audio"))
    media_node = etree.SubElement(
        audio, _qn(P_NS, "cMediaNode"), vol="80000", showWhenStopped="0"
    )
    media_time_node = etree.SubElement(
        media_node,
        _qn(P_NS, "cTn"),
        id=str(first_id + 4),
        fill="hold",
        display="0",
    )
    media_conditions = etree.SubElement(media_time_node, _qn(P_NS, "stCondLst"))
    etree.SubElement(
        media_conditions, _qn(P_NS, "cond"), delay="indefinite"
    )
    end_conditions = etree.SubElement(media_time_node, _qn(P_NS, "endCondLst"))
    end_condition = etree.SubElement(
        end_conditions, _qn(P_NS, "cond"), evt="onStopAudio", delay="0"
    )
    end_target = etree.SubElement(end_condition, _qn(P_NS, "tgtEl"))
    etree.SubElement(end_target, _qn(P_NS, "sldTgt"))
    target = etree.SubElement(media_node, _qn(P_NS, "tgtEl"))
    etree.SubElement(target, _qn(P_NS, "spTgt"), spid=str(shape_id))


def _set_slide_transition(slide_root: etree._Element, duration_ms: int) -> None:
    transitions = list(slide_root.iter(_qn(P_NS, "transition")))
    if not transitions:
        transition = etree.Element(_qn(P_NS, "transition"))
        timing = slide_root.find(_qn(P_NS, "timing"))
        ext_list = slide_root.find(_qn(P_NS, "extLst"))
        next_part = timing if timing is not None else ext_list
        if next_part is None:
            slide_root.append(transition)
        else:
            slide_root.insert(slide_root.index(next_part), transition)
        transitions.append(transition)
    for transition in transitions:
        transition.set("advClick", "1")
        transition.set("advTm", str(duration_ms))


def _add_relationship(
    relationships: etree._Element, relationship_id: str, relationship_type: str, target: str
) -> None:
    etree.SubElement(
        relationships,
        _qn(PACKAGE_REL_NS, "Relationship"),
        Id=relationship_id,
        Type=relationship_type,
        Target=target,
    )


def _choose_icon_part(existing_names: set[str], archive: ZipFile) -> str:
    base = "ppt/media/slidenarrator_transparent.png"
    suffix = 2
    candidate = base
    while candidate in existing_names:
        if archive.read(candidate) == TRANSPARENT_PNG:
            return candidate
        candidate = f"ppt/media/slidenarrator_transparent_{suffix}.png"
        suffix += 1
    return candidate


def _choose_audio_part(
    page: int,
    existing_names: set[str],
    previous_parts: Iterable[str],
) -> str:
    for part in previous_parts:
        if part in existing_names:
            return part
    base = f"ppt/media/slidenarrator_audio_slide_{page:03d}.wav"
    suffix = 2
    candidate = base
    while candidate in existing_names:
        candidate = f"ppt/media/slidenarrator_audio_slide_{page:03d}_{suffix}.wav"
        suffix += 1
    return candidate


def _ensure_content_types(root: etree._Element) -> None:
    defaults = {
        item.get("Extension", "").casefold(): item
        for item in root.findall(_qn(CONTENT_TYPES_NS, "Default"))
    }
    override_tag = _qn(CONTENT_TYPES_NS, "Override")
    for extension, content_type in (("wav", "audio/x-wav"), ("png", "image/png")):
        item = defaults.get(extension)
        if item is None:
            item = etree.Element(
                _qn(CONTENT_TYPES_NS, "Default"),
                Extension=extension,
                ContentType=content_type,
            )
            first_override = next(
                (
                    index
                    for index, child in enumerate(root)
                    if child.tag == override_tag
                ),
                len(root),
            )
            root.insert(first_override, item)
        elif extension == "wav":
            item.set("ContentType", content_type)

    default_tag = _qn(CONTENT_TYPES_NS, "Default")
    first_override = next(
        (
            index
            for index, child in enumerate(root)
            if child.tag == override_tag
        ),
        len(root),
    )
    for item in list(root.findall(default_tag)):
        if root.index(item) > first_override:
            root.remove(item)
            root.insert(first_override, item)
            first_override += 1


def _enable_slideshow_options(
    archive: ZipFile,
    content_types: etree._Element,
    updates: dict[str, bytes],
) -> None:
    properties_part = _presentation_properties_part(archive)
    if properties_part is None:
        properties_part = "ppt/presProps.xml"
        relationships_part = _relationships_part("ppt/presentation.xml")
        relationships = etree.fromstring(archive.read(relationships_part))
        relationship_id = _new_relationship_id(
            relationships, "rIdSlideNarratorPresProps"
        )
        _add_relationship(
            relationships, relationship_id, REL_PRES_PROPS, "presProps.xml"
        )
        updates[relationships_part] = _serialize_xml(relationships)

    if properties_part in archive.namelist():
        properties = _read_presentation_properties(archive, properties_part)
    else:
        properties = etree.Element(
            _qn(P_NS, "presentationPr"), nsmap={"p": P_NS}
        )

    show_properties = properties.findall(_qn(P_NS, "showPr"))
    if len(show_properties) > 1:
        raise ValueError("PowerPoint contains multiple slide show properties.")
    if show_properties:
        show = show_properties[0]
    else:
        show = etree.Element(_qn(P_NS, "showPr"))
        following = next(
            (
                child
                for child in properties
                if child.tag in {_qn(P_NS, "clrMru"), _qn(P_NS, "extLst")}
            ),
            None,
        )
        if following is None:
            properties.append(show)
        else:
            properties.insert(properties.index(following), show)
    show.set("useTimings", "1")
    show.set("showNarration", "1")
    updates[properties_part] = _serialize_xml(properties)

    overrides = [
        item
        for item in content_types.findall(_qn(CONTENT_TYPES_NS, "Override"))
        if item.get("PartName") == f"/{properties_part}"
    ]
    if len(overrides) > 1:
        raise ValueError("PowerPoint contains duplicate presentation properties content types.")
    if overrides:
        overrides[0].set("ContentType", PRES_PROPS_CONTENT_TYPE)
    else:
        etree.SubElement(
            content_types,
            _qn(CONTENT_TYPES_NS, "Override"),
            PartName=f"/{properties_part}",
            ContentType=PRES_PROPS_CONTENT_TYPE,
        )


def _write_package(
    input_path: Path,
    output_path: Path,
    updates: dict[str, bytes],
    media_files: dict[str, Path | bytes],
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        dir=output_path.parent,
        prefix=f".{output_path.stem}.",
        suffix=".pptx",
        delete=False,
    ) as temporary_file:
        temporary_path = Path(temporary_file.name)
    try:
        with ZipFile(input_path, "r") as source, ZipFile(
            temporary_path, "w", allowZip64=True
        ) as destination:
            existing_names = set(source.namelist())
            for info in source.infolist():
                if info.filename in updates:
                    data = updates[info.filename]
                elif info.filename in media_files:
                    media_source = media_files[info.filename]
                    data = media_source if isinstance(media_source, bytes) else media_source.read_bytes()
                else:
                    data = source.read(info.filename)
                destination.writestr(info, data)

            for part, data in updates.items():
                if part not in existing_names:
                    destination.writestr(
                        part,
                        data,
                        compress_type=ZIP_DEFLATED,
                        compresslevel=6,
                    )

            for part, media_source in media_files.items():
                if part in existing_names:
                    continue
                data = media_source if isinstance(media_source, bytes) else media_source.read_bytes()
                destination.writestr(
                    part,
                    data,
                    compress_type=ZIP_DEFLATED,
                    compresslevel=6,
                )
        temporary_path.replace(output_path)
    finally:
        temporary_path.unlink(missing_ok=True)


def embed_presentation(
    input_path: Path,
    audio_dir: Path,
    output_path: Path,
    slide_pause: float,
    voice_credit: str,
) -> list[tuple[int, float, int]]:
    input_path = input_path.expanduser()
    output_path = output_path.expanduser()
    if input_path.resolve() == output_path.resolve():
        raise ValueError("出力PPTXに入力ファイルと異なるパスを指定してください。")
    if not math.isfinite(slide_pause) or slide_pause < 0:
        raise ValueError("スライド切り替え待機時間は0秒以上にしてください。")

    presentation = Presentation(input_path)
    slide_count = len(presentation.slides)
    plans: list[SlideAudio] = []
    missing: list[int] = []
    for page, slide in enumerate(presentation.slides, 1):
        audio_path = slide_audio_path(audio_dir, page)
        if audio_path.is_file():
            plans.append(
                SlideAudio(
                    page=page,
                    part="",
                    path=audio_path,
                    duration=read_wav_duration(audio_path),
                )
            )
        elif get_notes_text(slide):
            missing.append(page)
    if missing:
        pages = ", ".join(str(page) for page in missing)
        raise FileNotFoundError(f"台本のあるスライドのWAVがありません: {pages}")
    if not plans:
        raise FileNotFoundError(f"音声ファイルが見つかりません: {audio_dir}")

    updates: dict[str, bytes] = {}
    media_files: dict[str, Path | bytes] = {}
    output_timings: list[tuple[int, float, int]] = []
    with ZipFile(input_path, "r") as archive:
        existing_names = set(archive.namelist())
        slide_parts = _slide_part_paths(archive)
        if len(slide_parts) != slide_count:
            raise ValueError("PowerPointのスライド数とパッケージ構造が一致しません。")
        presentation_root = etree.fromstring(archive.read("ppt/presentation.xml"))
        slide_size = presentation_root.find(_qn(P_NS, "sldSz"))
        if slide_size is None:
            raise ValueError("PowerPoint package does not declare slide dimensions.")
        slide_width = int(slide_size.get("cx", "0"))
        slide_height = int(slide_size.get("cy", "0"))

        content_types = etree.fromstring(archive.read("[Content_Types].xml"))
        _ensure_content_types(content_types)
        _enable_slideshow_options(archive, content_types, updates)
        updates["[Content_Types].xml"] = _serialize_xml(content_types)
        icon_part = _choose_icon_part(existing_names, archive)
        media_files[icon_part] = TRANSPARENT_PNG
        credit_added = False

        for plan in plans:
            slide_part = slide_parts[plan.page - 1]
            rels_part = _relationships_part(slide_part)
            slide_root = etree.fromstring(archive.read(slide_part))
            if rels_part in existing_names:
                relationships = etree.fromstring(archive.read(rels_part))
            else:
                relationships = etree.Element(
                    _qn(PACKAGE_REL_NS, "Relationships"),
                    nsmap={None: PACKAGE_REL_NS},
                )

            _, previous_media_parts = _remove_previous_voice_maker_shapes(
                slide_root, relationships, slide_part, plan.page
            )
            audio_part = _choose_audio_part(
                plan.page, existing_names, previous_media_parts
            )
            media_files[audio_part] = plan.path

            audio_relationship_id = _new_relationship_id(
                relationships, f"rIdSlideNarratorAudio{plan.page}"
            )
            media_relationship_id = _new_relationship_id(
                relationships, f"rIdSlideNarratorMedia{plan.page}"
            )
            icon_relationship_id = _new_relationship_id(
                relationships, f"rIdSlideNarratorIcon{plan.page}"
            )
            audio_target = posixpath.relpath(
                audio_part, posixpath.dirname(slide_part)
            )
            icon_target = posixpath.relpath(
                icon_part, posixpath.dirname(slide_part)
            )
            _add_relationship(
                relationships, audio_relationship_id, REL_AUDIO, audio_target
            )
            _add_relationship(
                relationships, media_relationship_id, REL_MEDIA, audio_target
            )
            _add_relationship(
                relationships, icon_relationship_id, REL_IMAGE, icon_target
            )

            shape_id = _ensure_audio_shape(
                slide_root,
                plan.page,
                audio_relationship_id,
                media_relationship_id,
                icon_relationship_id,
            )
            _append_audio_timing(
                slide_root, shape_id, round(plan.duration * 1000)
            )
            duration_ms = round(
                (
                    plan.duration
                    + slide_pause
                )
                * 1000
            )
            _set_slide_transition(slide_root, duration_ms)
            if plan.page == 1:
                _ensure_voice_credit(
                    slide_root, voice_credit, slide_width, slide_height
                )
                credit_added = True

            updates[slide_part] = _serialize_xml(slide_root)
            updates[rels_part] = _serialize_xml(relationships)
            output_timings.append((plan.page, plan.duration, duration_ms))

        if not credit_added:
            cover_part = slide_parts[0]
            cover_root = etree.fromstring(archive.read(cover_part))
            _ensure_voice_credit(
                cover_root, voice_credit, slide_width, slide_height
            )
            updates[cover_part] = _serialize_xml(cover_root)

    _write_package(input_path, output_path, updates, media_files)
    return output_timings


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="WAVをスライドに埋め込み、自動再生と自動ページ送りを設定します。"
    )
    parser.add_argument("pptx", type=Path, help="入力PowerPointファイル")
    parser.add_argument(
        "--config", type=Path, default=project_root() / "config.toml",
        help="設定TOMLファイル",
    )
    parser.add_argument("--output", type=Path, help="出力PPTXのパス")
    parser.add_argument("--audio-root", type=Path, help="audioディレクトリの親パス")
    parser.add_argument("--slide-pause", type=float, help="音声終了後の待機時間（秒）")
    return parser


def main(argv: list[str] | None = None) -> None:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        settings = load_settings(args.config)
        slide_pause = (
            args.slide_pause if args.slide_pause is not None else settings.slide_pause
        )
        if not math.isfinite(slide_pause) or slide_pause < 0:
            raise ValueError("slide-pause は有限の0以上の数値で指定してください。")
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    if not args.pptx.is_file():
        parser.error(f"PPTXファイルが見つかりません: {args.pptx}")

    output_path = args.output or args.pptx.with_name(
        f"{args.pptx.stem}_音声付き{args.pptx.suffix}"
    )
    audio_dir = audio_directory_for(args.pptx, args.audio_root)
    started = time.perf_counter()
    try:
        with VoicevoxEngine(settings) as engine:
            speaker_name, _ = engine.validate_style()
        timings = embed_presentation(
            args.pptx,
            audio_dir,
            output_path,
            slide_pause,
            f"{VOICE_CREDIT_PREFIX}{speaker_name}",
        )
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    for page, duration, duration_ms in timings:
        print(
            f"Slide {page:03d}: 音声 {duration:.1f}秒 / "
            f"表示 {duration_ms / 1000:.1f}秒"
        )
    print(f"出力: {output_path}")
    print(f"処理時間: {time.perf_counter() - started:.1f}秒")


if __name__ == "__main__":
    main()
