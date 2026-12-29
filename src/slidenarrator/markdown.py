from __future__ import annotations

import re
from dataclasses import dataclass


_SLIDE_HEADING = re.compile(
    r"^##\s+Slide\s+([1-9]\d*)\s*:\s*(.*?)\s*$",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class SlideSection:
    page: int
    title: str
    body: str


def parse_slide_markdown(text: str, *, label: str) -> dict[int, SlideSection]:
    lines = text.splitlines()
    headings: list[tuple[int, int, str]] = []
    for index, line in enumerate(lines):
        match = _SLIDE_HEADING.match(line)
        if match:
            headings.append((index, int(match.group(1)), match.group(2).strip()))

    if not headings:
        raise ValueError(
            f"{label} has no slide sections; use headings like '## Slide 1: Title'."
        )

    sections: dict[int, SlideSection] = {}
    for heading_index, (line_index, page, title) in enumerate(headings):
        if page in sections:
            raise ValueError(f"{label} contains duplicate Slide {page} sections.")
        end = (
            headings[heading_index + 1][0]
            if heading_index + 1 < len(headings)
            else len(lines)
        )
        body = "\n".join(lines[line_index + 1 : end]).strip()
        sections[page] = SlideSection(page=page, title=title, body=body)
    return sections


def validate_slide_sections(
    sections: dict[int, SlideSection], page_count: int, *, label: str
) -> None:
    expected = set(range(1, page_count + 1))
    actual = set(sections)
    missing = sorted(expected - actual)
    extra = sorted(actual - expected)
    if missing or extra:
        details: list[str] = []
        if missing:
            details.append("missing: " + ", ".join(map(str, missing)))
        if extra:
            details.append("out of range: " + ", ".join(map(str, extra)))
        raise ValueError(f"{label} slide sections do not match the PPTX ({'; '.join(details)}).")


def render_slide_markdown(
    lecture_title: str,
    slides: list[tuple[int, str, str]],
) -> str:
    title = " ".join(lecture_title.splitlines()).strip() or "Lecture"
    sections = [f"# {title}"]
    for page, slide_title, body in slides:
        heading_title = " ".join(slide_title.splitlines()).strip() or f"Slide {page}"
        sections.extend(
            [
                "",
                f"## Slide {page}: {heading_title}",
                "",
                body.strip(),
            ]
        )
    return "\n".join(sections).rstrip() + "\n"


def is_reading_script(text: str) -> bool:
    return bool(re.search(r"[ぁ-ゖァ-ヶー]", text)) and not bool(
        re.search(r"[一-龯々〆ヵヶA-Za-zＡ-Ｚａ-ｚ]", text)
    )
