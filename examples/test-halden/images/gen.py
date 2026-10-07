"""Halden Nocturne launch images (gpt-image-2.5 flare, one visual world). Cut-out made separately with sunburst."""
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).parent
GEN = str(Path.home() / ".claude/skills/gpt2-image/generate.mjs")
WORLD = ("Photorealistic cinematic still, low-key night photography, near-black shadows (#0B0B0F), a single warm copper-amber "
         "practical light, no blue or teal, 35mm anamorphic lens, shallow depth of field, fine film grain, moody and premium. "
         "No text, no logos, no watermark. ")
PRODUCT = ("The headphone is exactly the one in the reference image: matte graphite-black over-ear headphone, thin brushed copper "
           "ring around each ear cup, black leather cushions, copper sliders. ")
JOBS = {
    "cover": (WORLD + PRODUCT + "The headphone rests on a dark slab of black stone, placed on the right third of the frame, lit by "
              "a thin copper rim light, haze in the air, the entire left half of the frame is deep empty black for a title.", True),
    "city": (WORLD + "A dense city street at night seen through a rain-streaked window, out-of-focus traffic lights and signs "
             "dissolved into warm amber bokeh, noisy and restless, the left two-thirds darker and calmer for text.", False),
    "detail": (WORLD + PRODUCT + "Extreme macro close-up of one ear cup: the brushed copper ring catching a sliver of light, the "
               "grain of the leather cushion, everything else falling into black. Vertical-friendly composition, subject centred.", True),
    "train": (WORLD + PRODUCT + "A woman in her 30s sits alone by the window of a late-night train, wearing the headphone, eyes "
              "closed, calm, city lights streaking past outside as copper blur. She is on the right third, facing left, the left "
              "side of the frame is dark and empty for text.", True),
}


def run(name):
    prompt, ref = JOBS[name]
    out = HERE / f"{name}.jpg"
    if out.exists():
        return f"{name}: exists"
    cmd = ["node", GEN, "--model", "flare", "--prompt", prompt, "--size", "1536x1024", "--quality", "medium",
           "--format", "jpeg", "--output", str(out)]
    if ref:
        cmd += ["--ref", str(HERE / "cut-nocturne.png")]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf8")
    return f"{name}: {'ok' if out.exists() else 'FAILED ' + (r.stderr or r.stdout)[-300:]}"


if __name__ == "__main__":
    with ThreadPoolExecutor(4) as ex:
        for line in ex.map(run, JOBS):
            print(line, flush=True)
