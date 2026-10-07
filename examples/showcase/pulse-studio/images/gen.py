"""PULSE studio images (gpt-image-2.5 via gpt2-image skill). One world: dark studio, hard signal-red key light, white rim strobes.
Cut-out first (sunburst, transparent), then flare shots using it as --ref so the athlete stays the same."""
import subprocess, sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).parent
GEN = str(Path.home() / ".claude/skills/gpt2-image/generate.mjs")
WORLD = ("Photorealistic high-energy sports campaign photograph, dark black boutique fitness studio, hard saturated signal-red "
         "(#FF3B1F) key light from one side and crisp white rim strobes, deep black shadows, sweat glistening, slight motion "
         "blur on limbs, haze in the air, shot on 35mm, high contrast, gritty fine grain, Nike-campaign energy. "
         "No text, no letters, no logos, no numbers, no watermark. ")
ATHLETE = "The athlete is the same woman as in the reference image: early 30s, dark hair in a high ponytail, black sports bra and black leggings. "
JOBS = {
    "cover": (WORLD + ATHLETE + "She sprints out of the saddle on a matte black indoor studio bike, mid-pedal stroke, face "
              "fierce and focused, shot from a low side angle. She fills the right half of the frame; the left half is "
              "deep black studio darkness with red haze, empty for a title.", "1536x1024", True),
    "studio": (WORLD + "Wide cinematic establishing shot of an empty boutique studio at night: a long row of matte black "
               "indoor bikes on the left and a row of black rowing machines on the right receding to a vanishing point, "
               "red light strips on the ceiling, haze, glossy black floor reflecting red. Symmetric, epic, no people.",
               "1536x1024", False),
    "strength": (WORLD + ATHLETE + "She explodes up from a heavy kettlebell swing, kettlebell at chest height, chalk dust in "
                 "the red light, mid-movement. Vertical composition, subject centred.", "1024x1536", True),
    "recovery": (WORLD + ATHLETE + "Calmer moment: she sits on a black mat in a deep hip-flexor stretch, eyes closed, "
                 "breathing, the red light softer and lower, the rest of the studio falling into black. Vertical composition, "
                 "subject centred.", "1024x1536", True),
}


def cutout():
    out = HERE / "cut-athlete.png"
    if out.exists():
        return "cut: exists"
    p = ("Photorealistic full-body photograph of a female athlete, early 30s, dark hair in a high ponytail, black sports bra "
         "and black leggings, black trainers, caught mid-air in an explosive jump lunge, arms driving, powerful and athletic, "
         "hard red key light from the left and white rim light, sweat sheen, sharp focus, the whole body in frame including "
         "feet and hands, isolated on a fully transparent background, no shadow, no floor, no text, no logos.")
    r = subprocess.run(["node", GEN, "--model", "sunburst", "--background", "transparent", "--format", "png", "--quality",
                        "medium", "--size", "1024x1536", "--prompt", p, "--output", str(out)], capture_output=True, text=True,
                       encoding="utf8")
    return f"cut: {'ok' if out.exists() else 'FAILED ' + (r.stderr or r.stdout)[-400:]}"


def run(name):
    prompt, size, ref = JOBS[name]
    out = HERE / f"{name}.jpg"
    if out.exists():
        return f"{name}: exists"
    cmd = ["node", GEN, "--model", "flare", "--prompt", prompt, "--size", size, "--quality", "medium",
           "--format", "jpeg", "--output", str(out)]
    if ref:
        cmd += ["--ref", str(HERE / "cut-athlete.png")]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf8")
    return f"{name}: {'ok' if out.exists() else 'FAILED ' + (r.stderr or r.stdout)[-400:]}"


if __name__ == "__main__":
    print(cutout(), flush=True)
    with ThreadPoolExecutor(4) as ex:
        for line in ex.map(run, JOBS):
            print(line, flush=True)
