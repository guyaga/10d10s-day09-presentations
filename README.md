<p align="center">
  <img src="cover.jpg" alt="Podium · Deck Maker" width="100%">
</p>

<h1 align="center">Podium · Deck Maker</h1>
<p align="center">
  A Claude Code skill by <a href="https://bestguy.ai">Guy Aga</a> · part of the presentations pack
</p>
<p align="center">
  <img src="https://img.shields.io/badge/Output-Editable%20PowerPoint-E63B2E?style=flat-square" alt="PowerPoint">
  <img src="https://img.shields.io/badge/Skill-podium-111111?style=flat-square" alt="Skill">
  <img src="https://img.shields.io/badge/Hebrew-Full%20RTL-E8E4DD?style=flat-square&labelColor=111111" alt="Hebrew RTL">
</p>

## At a glance

- **What it makes:** a finished, editable PowerPoint deck (.pptx) from a brief of a few lines, with storyline, on-brand design, images or video clips, animation and speaker notes, in English or right-to-left Hebrew.
- **Good for:** sales and pitch decks; board decks in Hebrew sent as PDF; launch keynotes with a full script in the notes; webinar or lesson slides in your brand.
- **Models and tools:** python-pptx with its own layout engine, rendered and checked in PowerPoint or LibreOffice. Optional: GPT Image 2.5 for images (Codex CLI on a ChatGPT plan, or the `gpt2-image` skill with an API key), AI video clips from Kling 4.5 or other video skills, ffmpeg for video inside slides.
- **What you need:** Python 3.10+ (`pip install python-pptx pillow lxml fonttools`, plus `pip install pymupdf` on Mac) and PowerPoint or LibreOffice. For images, CLI first: `npm i -g @openai/codex`, then `codex login`; or `OPENAI_API_KEY` with the `gpt2-image` skill. Runs with no key: decks are then type-led or use your own photos.
- **Cost:** free for type-only decks, your own photos or the Codex route on a ChatGPT plan; about $0.04-0.17 per generated image with the OpenAI API (the total is said before a big batch).
- **Time:** minutes to an hour for a first deck, depending on slide count, images and the per-slide checks.
- **Works with:** brand-kit (brand colours, fonts and logo), gpt2-image, kling, seedance, happy-wan, motion-studio.
- **Install:** Members: copy the install prompt from the skill's page at guyaga.club. Or by hand: `git clone https://github.com/guyaga/10d10s-day09-presentations ~/.claude/skills/podium`

**Install** — paste into Claude Code:
```
Install the Podium skill from https://github.com/guyaga/10d10s-day09-presentations by cloning it to ~/.claude/skills/podium (or "git pull" there if it exists), run "pip install python-pptx pillow lxml fonttools" (and "pip install pymupdf" on Mac), then run "python engine/doctor.py brands/example-dark.json" in that folder and fix anything it reports, then build the example with "python engine/preview.py examples/northwind/deck.json examples/northwind/test.pptx" and show me the contact sheet.
```

**First requests to try:**
- "Build a 10-slide sales deck for our product, brand from https://example.com. Audience: marketing directors. Goal: book a demo."
- "מצגת של 8 שקפים בעברית לדירקטוריון, נשלחת כ־PDF, בלי תמונות."
- "An 8-slide launch keynote, dark and cinematic, full script in the notes, click-by-click."

---

## What is This?

**Podium turns a brief of a few lines into a finished presentation**: designed, on brand, animated, and fully editable in PowerPoint. In English or in real right-to-left Hebrew.

What used to take days or weeks of nudging text boxes and hunting for images now takes hours, sometimes minutes. And the result looks like a design studio made it, not like a template and not like generic AI output.

> **Upgrading from the old `pptx-ai-presentations` skill?** Podium replaces it. Paste the install prompt below; you can delete the old `~/.claude/skills/pptx-ai-presentations` folder afterwards.

---

## Why It's Different

| | What you get |
|---|---|
| **A marketer's mind first** | Before any design it defines who's in the room, what they must decide and the one ask at the end. Every slide has to move the decision forward. |
| **Industry-standard design** | Every layout is built on a 12-column grid with a fixed type scale, real hierarchy and contrast checked to 4.5:1. Professional design rules, not AI slop. No templates. |
| **31 slide types, 54 layouts, 3 design directions** | Cover, statement, KPIs, process, timeline, comparison, real-data charts, pricing, gallery, case study, long-form text, FAQ, native tables, funnels, 2x2 matrix / SWOT, org charts, roadmaps, product in a laptop or phone, testimonials, logo walls, before/after, pyramids and video. Bold, editorial or soft. No two decks look alike. |
| **Video inside the slides** | Looping cinematic backgrounds and product clips that play automatically in PowerPoint: AI video from your Kling, Seedance or Higgsfield skills, motion graphics from Motion Studio, or your own footage. |
| **Your brand, straight from your website** | Colours, fonts and logo pulled from your site (or a brand file), applied to every slide. |
| **Real Hebrew** | The whole layout mirrors: steps read from the right, ₪ on the correct side, charts and legends right to left, English words in the right order inside Hebrew lines. |
| **Every slide checked** | Each slide is rendered and inspected before you get the file: text that doesn't fit, weak contrast, orphan words and broken layouts are fixed on the way. |
| **Images your way** | GPT Image 2.5 through the OpenAI API (about 4–17 cents an image), or Codex CLI on the ChatGPT plan you already have. Or use your own photos, or go type-only. |
| **A real file, with a script** | A normal .pptx: edit every word, colour and chart number. Built-in animation, speaker notes with a full script or talking points, and engagement moments for live talks. |

---

## Prerequisites

- [ ] **Claude Code** (Pro or Max subscription)
- [ ] **Python 3** with `python-pptx pillow lxml fonttools` (the install prompt does this)
- [ ] **PowerPoint** (Windows/Mac) or **LibreOffice** (free, any OS) to render and check slides
- [ ] Optional: **Codex CLI** (for images on your ChatGPT plan) or an **OpenAI API key** (the same key as the GPT Image 2.5 skill, `gpt2-image`)

No key is needed for the engine itself.

---

## Install

The install prompt is at the top of this page.

### Manual way

```bash
git clone https://github.com/guyaga/10d10s-day09-presentations ~/.claude/skills/podium
cd ~/.claude/skills/podium
pip install python-pptx pillow lxml fonttools
python engine/doctor.py brands/example-dark.json
```

`doctor.py` checks Python, packages, the renderer and your brand fonts, and prints the exact fix for anything missing.

---

## How to Use It

Ask in plain words, or call it with `/podium`. It asks you once for anything the brief leaves out, shows you the storyline (one line per slide) for approval, then builds, checks and delivers the file.

### A sales deck from your website
```
Build a 10-slide sales deck for our product, pulling our brand from https://example.com.
Audience: marketing directors. Goal: book a demo. I'll present it live on Zoom.
```

### A Hebrew board deck, sent as a PDF
```
מצגת של 12 שקפים בעברית לדירקטוריון: בקשה לאשר הרחבה. נשלחת כ־PDF, אז צפיפות מפורטת.
גרף אמיתי מהנתונים שאתן לך ו־Case study אחד. בלי תמונות.
```

### A launch keynote with images
```
An 8-slide launch keynote, minimal text, full script in the speaker notes,
click-by-click animation, dark and cinematic. Generate a consistent set of images.
```

### Useful follow-ups
- "Switch to the editorial direction" · "make it soft"
- "No animation, it's going out as a PDF" · "click-by-click, I'm presenting"
- "Make the same deck in English" (you get a full twin, layout mirrored)
- "Use the photos in this folder"

---

## What's in the Repo

| Path | What it is |
|---|---|
| `SKILL.md` | The skill: the full workflow Claude follows |
| `engine/deck.py` | The layout engine: 31 slide types, 54 layouts, grid, type scale, RTL, contrast, charts, tables, video |
| `engine/motion.py` | Native PowerPoint animation and transitions |
| `engine/preview.py` | Build + render + contact sheet + checks |
| `engine/doctor.py` · `engine/install_fonts.py` | Setup check and clean font installs |
| `references/` | Design rules, slide types and limits, storylines, pitch craft |
| `brands/` | Sample brand files: light (`example-northwind.json`) and dark with Hebrew fonts (`example-dark.json`) |
| `examples/` | Complete decks to learn from and rebuild: corporate, Hebrew, launch, board review, real estate, media kit, English/Hebrew twins, and a deck that uses every business slide type and video |

Rebuild any example: `python engine/preview.py examples/<name>/deck.json examples/<name>/out.pptx`

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `doctor.py` says a font is MISSING | `python engine/install_fonts.py "Font Name"` (Windows) or install it from fonts.google.com (Mac) |
| No preview images | Install PowerPoint or LibreOffice; on Mac also `pip install pymupdf` |
| A `WARN` line about text | Cut words, add a line break, or split the slide. Podium never lets text overflow silently. |
| Images aren't generating | `npm i -g @openai/codex` then `codex login`, or set `OPENAI_API_KEY` and install the `gpt2-image` skill. `doctor.py` shows which route is ready. |
| Fonts look different on another computer | Install the same fonts there, or export to PDF |

---

<p align="center">
  <a href="https://bestguy.ai">bestguy.ai</a> · Guy Aga © 2026
</p>

---

Made by Guy Aga for **Sparta by Guyaga**, the Hebrew-first AI club at https://guyaga.club. Members get the step-by-step video for this skill, the courses, hourly AI news and the community.
