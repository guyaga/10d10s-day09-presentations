"""Images for the fictional pita & grill chain (gpt-image-2.5 flare, one warm visual world)."""
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).parent
GEN = str(Path.home() / ".claude/skills/gpt2-image/generate.mjs")
BASE = ("Photorealistic editorial food and hospitality photograph for an Israeli pita and grill restaurant. "
        "Warm late-afternoon light, palette of cream, warm wood, terracotta orange and charcoal, 35mm lens, shallow depth of field, "
        "real camera grain. Absolutely no text, no letters, no words, no signage, no menus, no logos, no labels, no numbers, no watermark anywhere in the image. ")
JOBS = {
    "cover": (BASE + "Overhead-angled close shot of a rustic counter: freshly baked puffy pitas, a stuffed pita with grilled meat skewers, "
              "tahini, chopped salad, pickles and herbs, a hand reaching in. Subject on the right side, warm calm empty cream wall space on the left third.", "1536x1024"),
    "taboon": (BASE + "A baker's floured hands pulling a puffed pita out of a glowing stone taboon oven with a wooden peel, embers glowing, "
               "flour dust in the light, close and intimate.", "1536x1024"),
    "branch": (BASE + "Interior of a bright modern neighborhood pita restaurant: open kitchen with a charcoal grill, terracotta tiles, "
               "warm wood counter, a few seated guests eating, plants, lots of daylight, wide shot, no signs or menu boards on the walls.", "1536x1024"),
    "team": (BASE + "Three cheerful kitchen staff in matching plain charcoal aprons and plain caps standing together behind the grill counter, "
             "smiling, candid, diverse Israeli ages, smoke from the grill, mid shot, plain aprons without any print.", "1536x1024"),
    "grill": (BASE + "Close-up of skewers of meat and vegetables sizzling on a charcoal grill, flames and smoke, a pair of tongs, "
              "dramatic warm light, darker moody background on the left.", "1536x1024"),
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
