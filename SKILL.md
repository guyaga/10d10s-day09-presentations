---
name: pptx-ai-presentations
description: Create publication-quality branded PowerPoint presentations with AI-generated assets and storytelling frameworks. Uses nano-banano-pro for images, python-pptx for slide construction, 19 slide type catalog, 3 narrative frameworks. Supports brand customization. Use when the user wants to create a presentation, make a deck, build slides, generate a PPTX, or create a branded PowerPoint.
allowed-tools: Read, Write, Edit, Bash, Glob
---

# AI Presentations (python-pptx + Gemini)

Create publication-quality branded PowerPoint presentations from a topic — storytelling, images, and slide design all handled by AI.

## Two Ways to Use This

### Quick Start — "Just give me a topic"
```
Create a 20-slide presentation about AI in Marketing for executives
```
Claude picks the storytelling framework, generates images, builds every slide, delivers PPTX.

### Full Control — "I want to customize"
Define your brand, choose your framework, provide reference files, and guide every step.

---

## Setup

```bash
# Python packages
pip install python-pptx Pillow numpy

# Already have from Day 1:
# GEMINI_API_KEY for image generation

# Optional: Recraft for vector icons
# export RECRAFT_API_KEY="your-key"
```

---

## Providing Context for Better Results

**The more context you give, the better the presentation.** Claude is great at structure and design, but your domain knowledge makes the content accurate and relevant.

### What to Provide (if you have it)

| What | Why | How |
|------|-----|-----|
| **Existing presentation** | Claude reads it and improves/redesigns | "Here's my current deck: path/to/old.pptx" |
| **Documents/reports** | Data, stats, quotes to include | "Use data from path/to/report.pdf" |
| **Brand profile** | Colors, fonts, logo, tone (from Day 6) | "My brand profile is at ~/brand-profiles/mybrand/" |
| **Your logo** | Appears on every slide footer | "My logo is at path/to/logo.png" |
| **Target audience notes** | Shapes tone and depth | "This is for C-level executives who know nothing about AI" |
| **Specific data/numbers** | AI can't invent your real metrics | "Our revenue grew 40% YoY, 500K users, NPS of 72" |
| **Competitor decks** | Style reference | "I like how this deck looks: path/to/reference.pptx" |

> **Important:** Claude can generate compelling narratives, but **if your presentation needs real data** (revenue, metrics, research), provide it. AI-generated numbers are fabricated. Your data = accurate presentation.

---

## Brand Configuration

### Option A: Use Day 6 Brand Profile
If you built a brand profile in Day 6:
```
Use my brand profile from ~/brand-profiles/mybrand/ for the presentation colors, fonts, and logo
```

### Option B: Define Inline
Tell Claude your brand:
```
My brand:
- Colors: #1a1a2e (dark), #e94560 (accent), #f5f5f5 (light), #d4d4d4 (neutral)
- Fonts: headline=Playfair Display, body=Inter, labels=JetBrains Mono
- Logo: ~/Documents/mylogo.png
- Style: modern, bold, tech-forward
```

### Option C: No Brand (Generic)
Just provide a topic — Claude uses a clean, professional default palette.

### Color Usage Rules (4 colors max)
| Role | Usage | Amount |
|------|-------|--------|
| **Primary dark** | Backgrounds, body text | 60-70% |
| **Accent** | CTAs, key numbers, labels | 2-3 elements per slide MAX |
| **Secondary** | Supporting shapes, cards | 15-20% |
| **Light** | Light backgrounds, text on dark | 15-20% |

---

## Storytelling Frameworks

Every great presentation tells a story. Choose one:

### Framework 1: "Why This Matters" (Default — business & education)
```
HOOK (1-2 slides) → PROBLEM (2-3) → SOLUTION (2-3) → PROOF (4-6) → APPLICATION (3-5) → ACTION (2-3) → CLOSE (1-2)
```

### Framework 2: "The Journey" (Product launches, thought leadership)
```
CONTEXT (1-2) → EVOLUTION (2-3) → REVELATION (2-3) → DEEP DIVE (4-6) → IMPACT (3-4) → FUTURE (2-3) → CLOSE (1-2)
```

### Framework 3: "Teach & Inspire" (Monroe's Motivated Sequence)
```
ATTENTION (1-2) → NEED (2-3) → SATISFACTION (3-5) → VISUALIZATION (3-5) → ACTION (2-3) → CLOSE (1-2)
```

---

## Image Generation

Uses nano-banano-pro (Day 1 skill) for AI-generated hero images and infographics.

### What Gets Generated
| Type | Count | Purpose |
|------|-------|---------|
| Hero images | 2-3 | Cover, full-bleed slides |
| Infographics | 2-4 | Diagrams, workflows, comparisons |
| Icons | 0-2 | Accents (optional — Recraft for vectors) |

### Image Prompting Rules
- **Always include brand color preamble** — only 4 colors allowed
- **End prompts with "No text, no labels, no words"** — text goes in python-pptx
- **Use 2K resolution** minimum
- **16:9 aspect ratio** for slides

### Optional: Recraft for Vector Icons
Recraft generates SVG-quality vector icons in brand colors. ~$5-10/month.
Not required — nano-banano-pro handles most visual needs.

---

## 19 Slide Type Catalog

Never repeat adjacent layouts. Mix dark, light, and accent backgrounds.

### Dark Background (11 types)
| Type | Key Feature |
|------|-------------|
| **Cover** | Asymmetric title + accent ring + hero image |
| **Stats Callout** | Giant accent number (110-160pt) |
| **Timeline** | Horizontal progression with dot nodes |
| **Split Image** | Text left 40% + image right 60% |
| **Flow Diagram** | 3-5 boxes with accent borders + arrows |
| **Quote** | Giant opening quote mark (200pt accent) |
| **Key Numbers** | 3 big stats (varied widths, not equal) |
| **2x2 Grid** | Asymmetric card layout |
| **Code Block** | Terminal aesthetic + SDK cards |
| **CTA** | Centered headline + accent buttons |
| **Thank You** | Minimal close + name + accent circle |

### Light Background (6 types)
| Type | Key Feature |
|------|-------------|
| **Problem/Stats** | Asymmetric stat cards |
| **Bento Zig-Zag** | Alternating left/right items |
| **Numbered Steps** | Circle numbers + red underlines |
| **Comparison Table** | Dark header + alternating rows |
| **Checklist** | Accent checkbox squares |
| **Before/After** | Split panels + VS circle |

### Accent Background (2 types)
| Type | Key Feature |
|------|-------------|
| **Red Accent** | Accent bg left + content right |
| **Warm Cards** | Neutral bg + elevated cards |

---

## Design Quality Rules (Enforced)

### Layout
1. **No 3-column equal grids** — use asymmetric layouts
2. **Every slide = different layout type**
3. **Alternate dark/light** — max 3 same-bg in a row
4. **30%+ white space** per slide

### Visual
5. **Only 4 brand colors** — no blue, green, purple unless in brand
6. **Flat design only** — no gradients, 3D, shadows, glow
7. **Geometric shapes only** — circles, rectangles, triangles, lines

### Content
8. **BANNED words:** "Elevate", "Seamless", "Unleash", "Leverage", "Cutting-edge", "Revolutionary"
9. **Max 6 bullets per slide, max 8 words per bullet**
10. **One idea per slide** — if it needs two, make two slides
11. **Specific over generic** — real numbers, named examples

### Typography
12. **Large serif headlines (34pt+)** vs small sans body (12-16pt)
13. **Accent mono caps labels** at top of every slide
14. **Accent 3pt lines** to separate sections (use sparingly)

---

## Pipeline

```
1. Gather brief (topic, audience, goal, slide count)
2. User provides reference files if available (data, existing decks, brand profile)
3. Select storytelling framework
4. Generate images with nano-banano-pro
5. Optional: Generate vector icons with Recraft + brand compliance
6. Build PPTX with python-pptx (varied layouts from 19-type catalog)
7. Quality check (colors, layouts, content, typography)
8. Deliver PPTX file
```

## Template Files

This skill includes template files in the repo:
- `pptx_builder_template.py` — Full PPTX builder with all 19 slide types and helper functions
- `generate_assets_template.mjs` — Image generation script with brand preamble
- `brand_compliance.py` — Color remapping script for brand-strict assets

Adapt these for each presentation — update the brand config section, content, and slide selection.

---

## Best Practices

1. **Provide real data** — AI can't invent your actual metrics. Give it numbers, quotes, research.
2. **Share existing materials** — old presentations, documents, reports give Claude context
3. **Start with the brief** — audience + goal shapes everything
4. **Use Day 6 brand profile** if you have one — instant brand consistency
5. **Review the storytelling arc** before building slides — structure > visuals
6. **Test with 10 slides first** — verify the style, then expand to 20-25
7. **Quality check the final deck** — open in PowerPoint, check every slide
