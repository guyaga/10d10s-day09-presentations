/**
 * Brand-Compliant Asset Generator Template
 * Uses nano-banano-pro skill (Gemini 3 Pro Image Preview)
 *
 * Usage:
 *   1. Set GEMINI_API_KEY environment variable
 *   2. Customize BRAND_PREAMBLE colors
 *   3. Customize the `images` array with your prompts
 *   4. Set OUTPUT_DIR
 *   5. Run: node generate_assets.mjs
 */

import { GoogleGenAI } from "@google/genai";
import * as fs from "node:fs";

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

// ══════════════════════════════════════
// BRAND CONFIG — CHANGE THESE COLORS
// ══════════════════════════════════════
const BRAND_PREAMBLE = `STRICT DESIGN RULES:
- Use ONLY these 4 colors: Black #111111, Signal Red #E63B2E, Paper/Beige #E8E4DD, Off-White #F5F3EE
- Swiss-design, architectural, minimal, editorial aesthetic
- Flat design — no gradients, no 3D effects, no glow
- Geometric shapes only — circles, rectangles, triangles, lines
- Clean edges, precise, technical feel
- Thin grid lines barely visible in background
- NO other colors allowed. Zero blue, green, purple, orange, yellow.`;

// ══════════════════════════════════════
// IMAGES TO GENERATE — CUSTOMIZE THESE
// ══════════════════════════════════════
const images = [
  {
    name: "hero_cover",
    ratio: "16:9",
    prompt: `${BRAND_PREAMBLE}\n\nCreate a dark premium hero image. [DESCRIBE YOUR VISUAL HERE]. No text, no labels, no words.`
  },
  {
    name: "info_diagram",
    ratio: "16:9",
    prompt: `${BRAND_PREAMBLE}\n\nCreate an infographic showing [DESCRIBE DATA/FLOW]. No text, no labels.`
  },
  // Add more as needed...
];

// ══════════════════════════════════════
// OUTPUT — CHANGE THIS PATH
// ══════════════════════════════════════
const OUTPUT_DIR = process.argv[2] || "./assets";

if (!fs.existsSync(OUTPUT_DIR)) {
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
}

// ══════════════════════════════════════
// GENERATE
// ══════════════════════════════════════
for (const img of images) {
  console.log(`Generating: ${img.name}...`);
  try {
    const response = await ai.models.generateContent({
      model: "gemini-3-pro-image-preview",
      contents: img.prompt,
      config: {
        responseModalities: ["TEXT", "IMAGE"],
        imageConfig: {
          aspectRatio: img.ratio,
          imageSize: "2K",
        },
      },
    });

    for (const part of response.candidates[0].content.parts) {
      if (part.inlineData && !part.thought) {
        const buffer = Buffer.from(part.inlineData.data, "base64");
        const path = `${OUTPUT_DIR}/${img.name}.png`;
        fs.writeFileSync(path, buffer);
        console.log(`  Saved: ${path}`);
      }
    }
  } catch (error) {
    console.error(`  Error generating ${img.name}: ${error.message}`);
  }
}

console.log("Done! Run brand_compliance.py next to remap colors.");
