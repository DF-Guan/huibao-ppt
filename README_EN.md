<div align="center">

<img src="docs/logo.png" width="120" alt="Report Master PPT logo"/>

# Report Master PPT Pro · huibao-ppt

**Turn a one-line brief into a native, fully editable, presentation-grade PPTX.**

[![CI](https://github.com/DF-Guan/huibao-ppt/actions/workflows/ci.yml/badge.svg)](https://github.com/DF-Guan/huibao-ppt/actions/workflows/ci.yml)
[![Version](https://img.shields.io/badge/version-2.0.0-blue.svg)](CHANGELOG.md)
[![License](https://img.shields.io/badge/license-source--available-orange.svg)](LICENSE)

</div>

---

## What it solves

AI-made decks fail three ways: **template-sameness**, **silent breakage**
(misaligned figures, overflow, black-boxed logos), and **nothing to say when
you present**. This skill ships an aesthetic methodology, a rendering engine and
three quality gates, so one sentence in gets you a deck that looks right,
reads right and speaks right.

> Free trial: the **Lite edition** `huibao-ppt-lite` (1 style × 12 core layouts). This repo is the **Pro edition** (3 styles × 23 layouts).

## Three styles, one flag apart

| Style | Character | Best for |
|---|---|---|
| `brutal` | Thick ink borders, hard shadows, acid yellow | Internal reviews, young teams |
| `dark_premium` | Navy field, brass gold, restrained | Client proposals, overseas decks |
| `editorial` | Serif display, asymmetric columns, inverted focus cells | Brand proposals, annual reviews |

## Highlights

- **23 layouts**: covers, TOC, stats, comparisons, lists, closings, native charts,
  photo walls, logo walls, org charts, timelines, scene pages, numbered shot stacks,
  staggered cards, free-form, quote pages, section pages, magazine triptych,
  newspaper figures, native tables — one composition per page
- **Aesthetic methodology** (`references/thinking.md`): five-dimension diagnosis,
  sample-based style selection, symptom→cause→fix table, eight-question self-review
- **Typography**: CJK/Latin font pairing, artistic text (stroke / gradient / vertical /
  italic serif / tracking), lining-figure auto-protection for numerals
- **Three quality gates**: preflight (pre-render) → LINT + alignment monitor (render)
  → read-back audit + one-command PNG export review (post-render)
- **Interaction**: clickable TOC jumps, back navigation, page transitions,
  speaker notes on every page

## Quick start

```bash
pip install -r requirements.txt

# User can't articulate a style? Generate a multi-style sample booklet in one command
python scripts/sample.py --title "Your topic" --lead "One-line intro" --stats "38 closed;214 revoked"

# Write a spec (copy an example), preflight, render
python scripts/preflight.py examples/deck-spec.example.json
python scripts/build_deck.py examples/deck-spec.example.json out.pptx --style editorial

# Read the deck back as text and reconcile it field by field against the spec
python scripts/inspect_deck.py out.pptx --spec examples/deck-spec.example.json

# Export PNGs plus a contact sheet: check the rhythm first, then each page
python scripts/export_preview.py out.pptx preview/
```

## License

[Source-available · Commercial license](LICENSE) · Copyright (c) 2026 DF · Report Master PPT

Source is public for reading, learning and non-commercial evaluation. **Commercial use, redistribution and resale require a license** — purchase via the official marketplace, or reach the author via [Issues](https://github.com/DF-Guan/huibao-ppt/issues).

Repo: https://github.com/DF-Guan/huibao-ppt · See [README.md](README.md) for the Chinese edition.
