---
name: slidenarrator
description: Follow SlideNarratorJP's authoritative specification for project development and lecture-material production.
---

# SlideNarratorJP

Before performing SlideNarrator development or lecture-material production work, read the [v1.1.0 specification](../../../docs/SlideNarrator_v1.1.0_SPEC.md), which inherits the applicable requirements of the v1.0.0 specification.

The specification is the single source of truth for project requirements, workflow, constraints, validation, and reporting. Follow it together with the current project implementation. Do not duplicate its detailed requirements in this Skill; update the specification when shared requirements change.

For lecture production:

1. Before writing or revising narration, visually review every slide using an available appropriate method, such as a PowerPoint view, Computer Use, or MCP; do not require any particular tool. SlideNarratorJP itself does not render slides. Understand text, formulas, figures, images, layout, visual reading order, and context across adjacent slides, and inspect GIF motion and its teaching meaning when possible. Treat text/coordinate extraction, image extraction, and OCR as aids, not substitutes for visual review. Disclose any inability to review visually. Follow specification sections 4.1-4.3.
2. Keep `narration.md` canonical; visually review and correct new drafts against the source slides page by page before presenting them to the teacher. Obtain teacher confirmation before synthesis and never revise confirmed narration. For standard case B, create `narration_kana.md` from the confirmed source using the context-aware conversion rules in the specification; ordinary Japanese sentences must not contain unnecessary spaces between words. Compare the result with the source and record it with `mark-kana-current`. Never use an existing spaced case-A script as case B. Case C is an optional alternative only when selected. The specification defines all conversion, preservation, and reading-validation requirements.
3. Preserve existing confirmed dictionary entries and English passages intended for English speech. The existing detector may treat a multiword product or technical name as English; correct its Japanese reading when necessary. Use preview audio when useful. Dictionary entries with unresolved accents are skipped with a warning; unresolved mathematical notation must be corrected before synthesis.
4. Before synthesis, inspect `status` and its approximate duration range; use actual WAV duration for an explicit time limit. Never shorten or rewrite confirmed narration automatically to meet a target. After synthesis/embedding, report actual WAV duration and total playback time including slide pauses.
5. Follow the specification for cache separation, safe embedding, and animation warnings. v1 does not synchronize narration with animations or automate pointer operations; do not remove or rewrite animations. Case B is the default; select case C only as documented in the specification.
