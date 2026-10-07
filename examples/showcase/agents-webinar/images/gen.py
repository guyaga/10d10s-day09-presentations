"""3 new images in the Sparta cinematic world (flare, medium)."""
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).parent
GEN = str(Path.home() / ".claude/skills/gpt2-image/generate.mjs")
BASE = ("Cinematic dark film still, near-monochrome charcoal and black palette with deep crimson red as the only colour, "
        "dramatic low-key light, volumetric haze, ancient Spartan world, 35mm anamorphic, photoreal, "
        "absolutely no text, no letters, no numbers, no logos, no writing on any screen. ")
JOBS = {
    "warrior-desk": BASE + ("A Spartan warrior in bronze helmet with red crest and red cloak sits at a massive ancient stone table at night, "
        "seen from a three-quarter back angle, facing three floating glowing panels of abstract soft red and white light above the table, "
        "embers in the air, stone columns in darkness. Subject on the right third, large dark calm empty area on the left third."),
    "night-hall": BASE + ("Wide shot of an empty ancient stone war hall at night, a long stone table in the middle with several softly glowing "
        "abstract light panels hovering over it like screens, a red cloak draped over a stone seat, a bronze helmet resting on the table, "
        "red rim light, smoke. Composition: table and glow on the right half, deep shadow on the left half."),
    "messenger": BASE + ("A lone Spartan messenger in a red cloak running fast along a ridge at dusk carrying a sealed scroll, "
        "motion blur in the cloak, mountains and mist below, red glow on the horizon. Small figure on the right third, "
        "vast dark sky with negative space on the left."),
}

def run(name):
    out = HERE / f"{name}.jpg"
    if out.exists():
        return f"{name}: exists"
    r = subprocess.run(["node", GEN, "--model", "flare", "--prompt", JOBS[name], "--size", "1536x1024", "--quality", "medium",
                        "--format", "jpeg", "--output", str(out)], capture_output=True, text=True, encoding="utf8")
    return f"{name}: {'ok' if out.exists() else 'FAILED ' + (r.stderr or r.stdout)[-300:]}"

if __name__ == "__main__":
    with ThreadPoolExecutor(3) as ex:
        for line in ex.map(run, JOBS):
            print(line, flush=True)
