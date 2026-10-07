"""Ledgerline QBR images: calm editorial, warm paper light, navy and a touch of blue."""
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).parent
GEN = str(Path.home() / ".claude/skills/gpt2-image/generate.mjs")
BASE = ("Calm editorial photograph for a financial annual report, soft overcast daylight, warm off-white (#F7F6F1) and deep navy palette "
        "with a restrained touch of cobalt blue, quiet, minimal, high-end print magazine look, real camera, no text, no numbers, no logos, no watermark. ")
JOBS = {
    "office": (BASE + "A quiet modern finance office in the morning, long oak table, two people reviewing documents near tall windows, seen from a distance, "
               "lots of calm wall and window space on the left, subjects small on the right.", "1536x1024"),
    "texture": (BASE + "Abstract close-up of stacked sheets of fine cream paper with crisp edges and thin navy ledger lines, one cobalt-blue sheet in the stack, "
                "raking soft light, shallow depth of field, graphic and minimal.", "1536x1024"),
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
