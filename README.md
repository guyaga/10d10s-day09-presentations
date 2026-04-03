<p align="center">
  <img src="cover.jpg" alt="AI Presentations — python-pptx + Gemini" width="100%">
</p>

<h1 align="center">Day 9 — AI Presentations</h1>
<p align="center">
  <strong>10 Days 10 Skills</strong> · Claude Code Course by <a href="https://bestguy.ai">Guy Aga</a>
</p>
<p align="center">
  <img src="https://img.shields.io/badge/Tools-python--pptx%20+%20Gemini-E63B2E?style=flat-square" alt="python-pptx">
  <img src="https://img.shields.io/badge/Skill-pptx--ai--presentations-111111?style=flat-square" alt="Skill">
  <img src="https://img.shields.io/badge/Level-Beginner-E8E4DD?style=flat-square&labelColor=111111" alt="Beginner">
</p>

---

## What is This?

This skill creates **publication-quality branded PowerPoint presentations** from a topic. Claude handles storytelling structure, AI image generation, slide design, and PPTX assembly — you get a polished 20+ slide deck.

### Two Ways to Use It

**Quick Start:**
```
Create a 20-slide presentation about AI in Marketing for executives
```
Claude does everything — picks the narrative, generates images, builds every slide.

**Full Control:**
```
Create a presentation about our Q4 results. Use my brand profile from ~/brand-profiles/mybrand/.
Here's the data: path/to/quarterly-report.pdf
Audience: board of directors. Goal: secure budget approval. Framework: "Why This Matters".
```

---

## What Makes This Different

| Feature | What You Get |
|---------|-------------|
| **Storytelling frameworks** | 3 narrative structures — your deck tells a story, not just shows slides |
| **19 slide types** | No two adjacent slides look the same — cover, stats, timeline, flow, quote, etc. |
| **AI-generated images** | Hero visuals and infographics generated on-brand with Gemini (Day 1 skill) |
| **Brand enforcement** | Your 4 colors only, no generic blue/purple AI defaults |
| **Design quality rules** | Banned filler words, max 6 bullets, asymmetric layouts, generous whitespace |

---

## Provide Your Own Content for Better Results

Claude generates great structure and design, but **your domain knowledge makes it accurate.**

| What to Provide | Why |
|----------------|-----|
| **Existing presentation** | Claude redesigns/improves it |
| **Documents, reports, PDFs** | Real data, stats, quotes to include |
| **Brand profile** (from Day 6) | Colors, fonts, logo, tone |
| **Your logo** (PNG) | Appears on every slide footer |
| **Specific numbers/metrics** | AI can't invent your real data — provide it |
| **Audience notes** | "C-level executives" vs "design students" changes everything |
| **Reference decks** | "I like how this deck looks" — Claude matches the style |

> **Important:** If your presentation needs real data (revenue, metrics, research), **provide it.** AI-generated numbers are fabricated. Your data = accurate presentation.

---

## Prerequisites

- [ ] **Claude Code** (Pro or Max subscription)
- [ ] **Gemini API Key** (already have from Day 1)
- [ ] **Python 3** with packages: `python-pptx`, `Pillow`, `numpy`
- [ ] Optional: your logo as PNG, brand colors

---

## Setup

### Step 1: Install Python Packages

```bash
pip install python-pptx Pillow numpy
```

### Step 2: Install the Skill

Open Claude Code and paste:

```
Install the pptx-ai-presentations skill from https://github.com/guyaga/10d10s-day09-presentations and help me set up everything needed to create branded PowerPoint presentations with AI-generated images.
```

### Manual Way

```bash
cd ~/.claude/skills/
git clone https://github.com/guyaga/10d10s-day09-presentations pptx-ai-presentations
```

---

## Included Template Files

This repo includes production-ready templates:

| File | Purpose |
|------|---------|
| `SKILL.md` | Claude Code skill with full pipeline docs |
| `pptx_builder_template.py` | Complete PPTX builder — 19 slide types, all helper functions |
| `generate_assets_template.mjs` | Image generation script with brand preamble |
| `brand_compliance.py` | Color remapping — forces all assets to your 4 brand colors |

---

## How to Use It

### Just a Topic
```
Create a 20-slide presentation about "The Future of AI in Education"
```

### With Your Brand
```
Create a presentation about AI tools for marketers.
My brand: colors #1a1a2e, #e94560, #f5f5f5, #d4d4d4. Logo at ~/mylogo.png.
20 slides, professional tone, for marketing managers.
```

### With Existing Content
```
Redesign my current presentation at ~/Documents/old-deck.pptx
Use my brand profile from ~/brand-profiles/mybrand/
Keep the data but improve the storytelling, visuals, and layout
```

### With Data Files
```
Create a Q4 results presentation using data from:
- ~/reports/q4-financials.pdf
- ~/reports/customer-metrics.csv
Audience: board of directors. 25 slides. "Why This Matters" framework.
```

---

## Storytelling Frameworks

| Framework | Best For | Arc |
|-----------|----------|-----|
| **"Why This Matters"** | Business, education | Hook → Problem → Solution → Proof → Application → Action → Close |
| **"The Journey"** | Product launches, thought leadership | Context → Evolution → Revelation → Deep Dive → Impact → Future → Close |
| **"Teach & Inspire"** | Training, motivation | Attention → Need → Satisfaction → Visualization → Action → Close |

---

## Troubleshooting

| Problem | Solution |
|---------|----------|
| "python-pptx not found" | `pip install python-pptx Pillow numpy` |
| Images look off-brand | Check that brand preamble includes your exact 4 hex codes |
| PPTX won't open | Verify file saved correctly, try opening in LibreOffice |
| Text is too small | Check font sizes in builder template (headlines should be 34pt+) |
| Colors are wrong | Run `brand_compliance.py` on all generated assets |

---

## Links

- [python-pptx Documentation](https://python-pptx.readthedocs.io/)
- [Course Page — bestguy.ai](https://bestguy.ai/course/10-days-10-skills)
- [HTML Skill Guide (Hebrew)](https://bestguy.ai/course/guides/day09-presentations.html)

---

<p align="center">
  <strong>10 Days 10 Skills</strong> — Claude Code Course<br>
  <a href="https://bestguy.ai">bestguy.ai</a> · Guy Aga © 2026
</p>
