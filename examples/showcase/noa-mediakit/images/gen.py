"""5 travel photos for the fictional creator Noa Ben-Ami (flare, medium). One visual world."""
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).parent
GEN = str(Path.home() / ".claude/skills/gpt2-image/generate.mjs")
BASE = ("Editorial travel photograph shot on 35mm film, Kodak Portra 400 look, soft warm golden-hour light, "
        "palette of warm cream, sand, terracotta and dusty rose, gentle film grain, natural and candid, "
        "no text, no letters, no signs, no logos, no watermark. ")
JOBS = {
    "cover": (BASE + "A young woman seen from behind in a flowing cream linen dress and straw hat standing on a whitewashed terrace "
              "looking out over a Mediterranean coastal village on cliffs and the sea at golden hour. Woman on the right third, "
              "calm open sky and sea on the left.", "1536x1024"),
    "portrait": (BASE + "Portrait of a woman in her early 30s, a travel creator, warm smile, dark wavy hair, wearing a simple rose linen shirt, "
                 "sitting by a sunlit stone window in an old town, soft window light, half-body, looking slightly off camera.", "1024x1536"),
    "hotel": (BASE + "A boutique hotel courtyard pool in the morning, terracotta tiles, olive trees, two lounge chairs with folded towels, "
              "a woven bag and sunglasses on a small table, no people.", "1536x1024"),
    "window": (BASE + "View through an airplane window at sunset over a sea of pink and gold clouds, a hand holding a small paper coffee cup "
               "in the foreground lower corner.", "1024x1536"),
    "market": (BASE + "A narrow old-town street market at golden hour, a woman seen from behind walking with a vintage leather suitcase, "
               "hanging rugs and ceramic bowls in soft focus, warm light rays.", "1024x1536"),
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
    with ThreadPoolExecutor(5) as ex:
        for line in ex.map(run, JOBS):
            print(line, flush=True)
