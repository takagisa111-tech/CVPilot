"""Generate the sample data in test_data/ (not part of the app – for testing and demos).

    python tools/generate_test_data.py                # 60 CVs into test_data/
    python tools/generate_test_data.py --n 120 --out my_test

Writes: resumes/ (Word, PDF and text CVs + 2 broken files), job_config.xlsx,
job_description.docx and ground_truth.xlsx (the right answer for every CV; the Screening
page uses it to show the accuracy). Same seed = same files. People with a photo in
assets/test_photos/ get a strong CV with their headshot embedded.
"""

import argparse
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core.data_gen import generate_test_data  # noqa: E402


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--n", type=int, default=60, help="number of CVs (default 60)")
    ap.add_argument("--out", default=str(ROOT / "test_data"), help="output folder (default test_data/)")
    ap.add_argument("--seed", type=int, default=42, help="random seed (default 42)")
    ap.add_argument("--illustrated", action="store_true", help="also give most CVs a drawn avatar")
    args = ap.parse_args()

    out = Path(args.out)
    if (out / "resumes").exists():  # start clean so old CVs do not mix with new ones
        shutil.rmtree(out / "resumes")
    info = generate_test_data(out, args.n, seed=args.seed, illustrated_photos=args.illustrated)
    print(f"{info['count']} CVs (+2 broken files) -> {info['resume_dir']}")
    print(f"config -> {info['config']}")
    print(f"ground truth -> {info['truth']}")


if __name__ == "__main__":
    main()
