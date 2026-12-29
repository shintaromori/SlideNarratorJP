---
name: slidenarrator
description: Follow SlideNarratorJP's authoritative specification for project development and lecture-material production.
---

# SlideNarratorJP

Before performing SlideNarrator development or lecture-material production work, read the [common specification](../../../docs/SlideNarrator_v1.0.0_SPEC.md).

The specification is the single source of truth for project requirements, workflow, constraints, validation, and reporting. Follow it together with the current project implementation. Do not duplicate its detailed requirements in this Skill; update the specification when shared requirements change.

For lecture production:

1. Before writing or revising narration, visually review every slide using an available appropriate method, such as a PowerPoint view, Computer Use, or MCP; do not require any particular tool. SlideNarratorJP itself does not render slides. Understand text, formulas, figures, images, layout, visual reading order, and context across adjacent slides, and inspect GIF motion and its teaching meaning when possible. Treat text/coordinate extraction, image extraction, and OCR as aids, not substitutes for visual review. Disclose any inability to review visually. Follow specification sections 4.1-4.3.
2. Keep `narration.md` canonical; generate only missing Japanese sections, and visually review and correct new drafts against the source slides page by page before presenting them to the teacher. Obtain teacher confirmation before synthesis. Never automatically revise teacher-confirmed narration. Convert approved/unchanged sections into `narration_kana.md` under section 5: read formulas, conditions, bounds, superscripts/subscripts, units, and theorem numbers unambiguously, and verify no meaning was added, lost, or reordered. Preserve English passages selected for English speech in their original spelling; route ordinary Japanese readings, names, and technical terms through VOICEVOX and the pronunciation dictionaries.
3. Apply the layered pronunciation dictionaries and preserve confirmed entries under section 6. Use preview audio for requested/uncertain corrections when useful; provisional or unresolved entries must not stop synthesis.
4. Before synthesis, inspect `status` and the kana-based duration estimate against any target using section 7. Never shorten or rewrite confirmed narration automatically to meet a target. After synthesis/embedding, report actual WAV duration and total playback time including slide pauses.
5. Follow section 8 for safe embedding and animation warnings. v1 does not synchronize narration with animations or automate pointer operations; do not remove or rewrite animations.
