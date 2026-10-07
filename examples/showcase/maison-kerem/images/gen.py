"""Maison Kerem images (gpt-image-2.5 flare, medium). One world: warm evening light, pale limestone, bronze, olive green."""
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).parent
GEN = str(Path.home() / ".claude/skills/gpt2-image/generate.mjs")
WORLD = ("Photorealistic cinematic architectural photograph, warm golden-hour to blue-hour evening light, pale honey limestone, "
         "brushed bronze details, olive trees and soft greenery, warm interior glow, palette of warm cream, sand, bronze and "
         "deep olive, calm and quiet luxury, shot on a medium-format camera with a tilt-shift lens, soft film grain, "
         "Architectural Digest editorial. No people, no text, no letters, no signage, no logos, no watermark. ")
JOBS = {
    "exterior": (WORLD + "A slender twelve-storey residential building of pale limestone with deep loggias and slim bronze "
                 "window frames, warm light glowing in many windows at dusk, two setback penthouse floors with planted "
                 "terraces on top, mature olive trees at the base, soft lavender sky. Building on the right half of the "
                 "frame, calm sky and trees on the left.", "1536x1024"),
    "lobby": (WORLD + "A double-height private garden lobby: a mature olive tree growing in a sunken stone courtyard under a "
              "skylight, travertine floor, bronze-framed glass walls, low warm lighting, benches of pale oak. Vertical "
              "composition.", "1024x1536"),
    "living": (WORLD + "A penthouse living room at sunset: floor-to-ceiling bronze-framed glass opening to a planted terrace "
               "and a distant city and sea horizon in warm haze, a low cream boucle sofa, travertine coffee table, oak floor, "
               "warm lamps just switched on. Wide, calm, lots of space.", "1536x1024"),
    "spa": (WORLD + "A residents' spa: a long indoor pool of still dark water lined in travertine, a vaulted limestone "
            "ceiling with a soft arch, warm indirect light grazing the stone, reflections on the water, one olive branch in "
            "a stone vase. Serene and empty.", "1536x1024"),
    "atelier": (WORLD + "Inside an architecture studio in the evening: a detailed pale architectural model of a slender "
                "residential tower with loggias on a long oak table, rolls of tracing paper, a brass desk lamp casting warm "
                "light, a large window behind with dusk sky. Vertical composition, model in the centre.", "1024x1536"),
}


def run(name):
    prompt, size = JOBS[name]
    out = HERE / f"{name}.jpg"
    if out.exists():
        return f"{name}: exists"
    r = subprocess.run(["node", GEN, "--model", "flare", "--prompt", prompt, "--size", size, "--quality", "medium",
                        "--format", "jpeg", "--output", str(out)], capture_output=True, text=True, encoding="utf8")
    return f"{name}: {'ok' if out.exists() else 'FAILED ' + (r.stderr or r.stdout)[-400:]}"


if __name__ == "__main__":
    with ThreadPoolExecutor(5) as ex:
        for line in ex.map(run, JOBS):
            print(line, flush=True)
