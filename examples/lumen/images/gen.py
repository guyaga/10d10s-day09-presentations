"""Lumen Coffee deck photos (gpt-image-2 via gpt2-image skill, model flare, quality medium)."""
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).parent
GEN = str(Path.home() / ".claude/skills/gpt2-image/generate.mjs")
BASE = ("Photorealistic editorial lifestyle photograph, warm soft morning window light, palette of warm cream, "
        "dark roast brown and a touch of amber, shallow depth of field, 35mm lens, natural film grain, "
        "real camera, no text, no logos, no watermark. ")
JOBS = {
    "cover": (BASE + "Close-up of a barista's hands pouring latte art into a ceramic cup on a light wooden counter "
              "in a bright modern tech office kitchen, laptops softly blurred in the background.", "1024x1536"),
    "capsules": (BASE + "A generic office kitchen counter with a plain capsule coffee machine and a heap of used "
                 "coffee capsules in a bin, slightly dull and tired mood, subject on the right third, large calm "
                 "empty cream wall on the left two thirds.", "1536x1024"),
    "barista": (BASE + "A friendly barista in a brown apron at a small pop-up coffee bar inside a modern tech office, "
                "chatting with two smiling employees holding cups, candid, mid shot.", "1024x1536"),
    "beans": (BASE + "An opened kraft paper delivery box on an office desk with three plain unlabeled kraft bags of "
              "freshly roasted coffee beans and a few loose beans, top-down at an angle, subject on the right "
              "third, lots of calm empty cream desk space on the left.", "1536x1024"),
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
    with ThreadPoolExecutor(4) as ex:
        for line in ex.map(run, JOBS):
            print(line, flush=True)
