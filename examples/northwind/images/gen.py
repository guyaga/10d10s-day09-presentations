"""Demo photos for the fictional Northwind brand (gpt-image-2.5, photoreal, neutral grade)."""
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).parent
GEN = str(Path.home() / ".claude/skills/gpt2-image/generate.mjs")
BASE = ("Photorealistic editorial business photograph, natural light, calm muted palette of warm off-white, navy and a touch of coral, "
        "shallow depth of field, real camera, no text, no logos, no watermark. ")
JOBS = {
    "warehouse": (BASE + "A modern logistics warehouse at dawn, tall racks, one worker in a navy jacket scanning a parcel, wide shot, "
                  "large calm empty area on the left.", "1536x1024"),
    "team": (BASE + "Four colleagues around a table in a bright office reviewing a printed route map, diverse, candid, mid shot.", "1536x1024"),
    "portrait-1": (BASE + "Head-and-shoulders portrait of a woman in her 40s, operations director, navy blazer, plain warm grey background.", "1024x1536"),
    "portrait-2": (BASE + "Head-and-shoulders portrait of a man in his 30s, head of data, simple sweater, plain warm grey background.", "1024x1536"),
    "portrait-3": (BASE + "Head-and-shoulders portrait of a woman in her 30s, customer success lead, light shirt, plain warm grey background.", "1024x1536"),
    "truck": (BASE + "A navy delivery van on a quiet city street at golden hour, side view, lots of sky above.", "1536x1024"),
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
