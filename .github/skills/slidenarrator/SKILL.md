---
name: slidenarrator
description: Follow SlideNarratorJP's authoritative specification for project development and lecture-material production.
---

# SlideNarratorJP

Before performing SlideNarrator development or lecture-material production work, read the [v1.1.0 specification](../../../docs/SlideNarrator_v1.1.0_SPEC.md), which inherits the applicable requirements of the v1.0.0 specification.

The specification is the single source of truth for project requirements, workflow, constraints, validation, and reporting. Follow it together with the current project implementation. Do not duplicate its detailed requirements in this Skill; update the specification when shared requirements change.

For lecture production:

1. Before writing or revising narration, visually review every slide using an available appropriate method, such as a PowerPoint view, Computer Use, or MCP; do not require any particular tool. SlideNarratorJP itself does not render slides. Understand text, formulas, figures, images, layout, visual reading order, and context across adjacent slides, and inspect GIF motion and its teaching meaning when possible. Treat text/coordinate extraction, image extraction, and OCR as aids, not substitutes for visual review. Disclose any inability to review visually. Follow specification sections 4.1-4.3.
2. Keep `narration.md` canonical; visually review and correct new drafts against the source slides page by page before presenting them to the teacher. Obtain teacher confirmation before synthesis. Never automatically revise teacher-confirmed narration. By default, synthesize the approved kanji-kana text directly; do not require full hiragana conversion or insert unnecessary spaces. Correct only necessary readings with the layered dictionaries or an optional page-complete `narration_speech.md`, and record reviewed corrections with `mark-speech-current`. Verify formulas, conditions, bounds, superscripts/subscripts, units, numbers, and theorem references preserve their meaning and order. The notation warning does not detect every incorrect reading.
3. Preserve existing confirmed dictionary entries and English passages intended for English speech. The existing detector may treat a multiword product or technical name as English; correct its Japanese reading when necessary. Use preview audio when useful. Dictionary entries with unresolved accents are skipped with a warning; unresolved mathematical notation must be corrected before synthesis.
4. Before synthesis, inspect `status` and its approximate duration range; use actual WAV duration for an explicit time limit. Never shorten or rewrite confirmed narration automatically to meet a target. After synthesis/embedding, report actual WAV duration and total playback time including slide pauses.
5. Follow the specifications for safe embedding and animation warnings. v1 does not synchronize narration with animations or automate pointer operations; do not remove or rewrite animations. The legacy `narration_kana.md` remains available with `--reading-mode kana`.
