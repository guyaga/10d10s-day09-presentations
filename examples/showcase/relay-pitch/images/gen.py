"""Relay pitch images: one visual world - deep violet night, lime light, cinematic."""
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).parent
GEN = str(Path.home() / ".claude/skills/gpt2-image/generate.mjs")
BASE = ("Cinematic photograph, deep indigo-violet night palette (#0E0B1F shadows) with a single electric lime-green light accent, "
        "soft volumetric haze, anamorphic lens, fine film grain, moody and premium, no text, no letters, no logos, no UI text, no watermark. ")
JOBS = {
    "cover": (BASE + "Abstract visualisation of an AI routing conversations: thousands of fine glowing threads of light converging from the right "
              "into one calm bright lime node, dark violet void, the left half of the frame almost empty and dark for a headline.", "1536x1024"),
    "signal": (BASE + "Macro abstract: a dark glass surface with flowing streams of tiny light particles sorted into neat parallel lanes, a few lanes lit lime, "
               "the rest soft violet, shallow depth of field, large dark empty area at the top.", "1536x1024"),
    "team": (BASE + "A small customer-support team at night in a modern Tel Aviv office, three people at screens wearing headsets, faces lit softly by monitors "
             "with a lime-tinted glow, candid, calm and focused, wide shot, subjects on the right side of the frame.", "1536x1024"),
    "city": (BASE + "Tel Aviv skyline at night seen from a rooftop, towers with lit windows, a long violet dusk sky, one tower lit faintly lime, "
             "the sea dark on the left, lots of sky above, wide panorama.", "1536x1024"),
}


def run(name):
    prompt, size = JOBS[name]
    out = HERE / f"{name}.jpg"
    if out.exists():
        return f"{name}: exists"
    r = subprocess.run(["node", GEN, "--model", "flare", "--prompt", prompt, "--size", size, "--quality", "medium",
                        "--format", "jpeg", "--output", str(out)], capture_output=True, text=True, encoding="utf8")
    return f"{name}: {'ok' if out.exists() else 'FAILED ' + (r.stderr or r.stdout)[-300:]}"


if __name__ == "__main__":
    with ThreadPoolExecutor(6) as ex:
        for line in ex.map(run, JOBS):
            print(line, flush=True)
