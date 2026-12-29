from __future__ import annotations

import hashlib
import json
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable
from zipfile import ZipFile

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from .core import get_notes_text
from .embed import P_NS, _slide_part_paths
from .markdown import is_reading_script

_ANIMATION_ELEMENTS = {
    "anim",
    "animClr",
    "animEffect",
    "animMotion",
    "animRot",
    "animScale",
    "set",
}


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_text(text: str) -> str:
    return sha256_bytes(text.encode("utf-8"))


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def canonical_hash(value: Any) -> str:
    encoded = json.dumps(
        value,
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
    ).encode("utf-8")
    return sha256_bytes(encoded)


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    contents = json.dumps(value, ensure_ascii=False, indent=2) + "\n"
    temporary_path = path.with_name(f".{path.name}.tmp")
    temporary_path.write_text(contents, encoding="utf-8")
    temporary_path.replace(path)


def _shape_items(shapes: Iterable[Any]) -> Iterable[Any]:
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _shape_items(shape.shapes)


def _chart_data(chart: Any) -> dict[str, Any]:
    categories = [category.label for category in chart.plots[0].categories]
    series = [
        {
            "name": item.name,
            "values": list(item.values),
        }
        for item in chart.series
    ]
    title = chart.chart_title.text_frame.text if chart.has_title else ""
    return {"title": title, "categories": categories, "series": series}


def _shape_data(
    shape: Any,
    page: int,
    index: int,
    work_dir: Path,
) -> tuple[dict[str, Any], list[dict[str, str]]]:
    text = shape.text.strip() if shape.has_text_frame else ""
    data: dict[str, Any] = {
        "index": index,
        "name": shape.name,
        "type": str(shape.shape_type),
        "left": int(shape.left),
        "top": int(shape.top),
        "width": int(shape.width),
        "height": int(shape.height),
        "text": text,
    }

    if shape.has_table:
        data["table"] = [
            [cell.text for cell in row.cells]
            for row in shape.table.rows
        ]
    if shape.has_chart:
        data["chart"] = _chart_data(shape.chart)

    images: list[dict[str, str]] = []
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        try:
            image = shape.image
        except ValueError as exc:
            if str(exc) != "no embedded image":
                raise
            data["image"] = {
                "status": "unavailable",
                "reason": "picture shape has no embedded image data",
            }
            return data, images
        image_bytes = image.blob
        image_hash = sha256_bytes(image_bytes)
        relative_path = Path("assets") / (
            f"slide_{page:03d}_{index:03d}_{image_hash[:12]}.{image.ext}"
        )
        asset_path = work_dir / relative_path
        if not asset_path.exists():
            asset_path.parent.mkdir(parents=True, exist_ok=True)
            asset_path.write_bytes(image_bytes)
        image_data = {
            "path": relative_path.as_posix(),
            "sha256": image_hash,
            "content_type": image.content_type,
        }
        data["image"] = image_data
        images.append(image_data)
    return data, images


def _slide_animations(input_path: Path, expected_count: int) -> list[list[str]]:
    summary: list[list[str]] = []
    with ZipFile(input_path) as archive:
        slide_parts = _slide_part_paths(archive)
        if len(slide_parts) != expected_count:
            raise ValueError("Slide count does not match the PPTX package structure.")
        for part in slide_parts:
            slide_root = etree.fromstring(archive.read(part))
            counts = Counter(
                node.tag.removeprefix(f"{{{P_NS}}}")
                for node in slide_root.iter()
                if node.tag.startswith(f"{{{P_NS}}}")
                and node.tag.removeprefix(f"{{{P_NS}}}") in _ANIMATION_ELEMENTS
            )
            summary.append(
                [f"{name} x{count}" for name, count in sorted(counts.items())]
            )
    return summary


def analyze_presentation(input_path: Path, work_dir: Path) -> dict[str, Any]:
    input_path = input_path.expanduser().resolve()
    presentation = Presentation(input_path)
    animation_summary = _slide_animations(input_path, len(presentation.slides))
    slides: list[dict[str, Any]] = []

    for page, slide in enumerate(presentation.slides, 1):
        slide_title = ""
        if slide.shapes.title is not None:
            slide_title = slide.shapes.title.text.strip()
        shapes: list[dict[str, Any]] = []
        images: list[dict[str, str]] = []
        for index, shape in enumerate(_shape_items(slide.shapes), 1):
            shape_data, shape_images = _shape_data(shape, page, index, work_dir)
            shapes.append(shape_data)
            images.extend(shape_images)
            if not slide_title and shape_data["text"]:
                slide_title = shape_data["text"].splitlines()[0].strip()
        slide_title = slide_title or f"Slide {page}"

        notes = get_notes_text(slide)
        slide_fingerprint = canonical_hash(
            {
                "title": slide_title,
                "shapes": shapes,
                "notes": notes,
                "animations": animation_summary[page - 1],
            }
        )
        slides.append(
            {
                "page": page,
                "title": slide_title,
                "notes": notes,
                "notes_sha256": sha256_text(notes),
                "notes_kind": (
                    "reading" if notes and is_reading_script(notes) else
                    "japanese" if notes else
                    "missing"
                ),
                "shapes": shapes,
                "images": images,
                "animations": animation_summary[page - 1],
                "fingerprint": slide_fingerprint,
            }
        )

    return {
        "schema_version": 1,
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "input": {
            "path": str(input_path),
            "name": input_path.name,
            "sha256": sha256_file(input_path),
        },
        "document_title": (
            presentation.core_properties.title.strip() or input_path.stem
        ),
        "slide_count": len(slides),
        "slides": slides,
    }
