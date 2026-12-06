"""Generate a realistic synthetic Hong Kong-style borehole rockhead dataset (no real site data)."""
import csv
import math
import random
from pathlib import Path


def generate_dataset(out_csv: Path, count: int = 60, seed: int = 2026) -> None:
    rng = random.Random(seed)
    # Synthetic local Hong Kong 1980-like site grid (240 m x 180 m, arbitrary non-site coordinates)
    x0, y0 = 830000.0, 820000.0
    width, height = 240.0, 180.0

    # Stratified jittered grid so borehole spacing mimics real GI campaigns
    cols, rows = 10, 6
    points = []
    idx = 0
    for r in range(rows):
        for c in range(cols):
            idx += 1
            gx = (c + 0.5) / cols
            gy = (r + 0.5) / rows
            e = x0 + max(4.0, min(width - 4.0, (gx + rng.uniform(-0.035, 0.035)) * width))
            n = y0 + max(4.0, min(height - 4.0, (gy + rng.uniform(-0.055, 0.055)) * height))

            # Synthetic smooth buried granite ridge + weathering trough (mPD)
            u = (e - x0) / width
            v = (n - y0) / height
            ridge = 6.5 * math.exp(-((u - 0.25) ** 2 / 0.14 + (v - 0.72) ** 2 / 0.16))
            valley = -9.5 * math.exp(-((u - 0.72) ** 2 / 0.12 + (v - 0.28) ** 2 / 0.15))
            slope = -7.0 * u + 4.5 * v - 3.2
            ripple = 1.1 * math.sin(2.4 * math.pi * u) * math.cos(1.6 * math.pi * v)
            z = slope + ridge + valley + ripple + rng.uniform(-0.35, 0.35)

            hole_id = f"PD{idx - 48:02d}" if idx > 48 else f"BH{idx:02d}"
            points.append((hole_id, round(e, 2), round(n, 2), round(z, 2)))

    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Drillhole Number", "Easting", "Northing", "Rockhead (mPD)"])
        w.writerows(points)


if __name__ == "__main__":
    target = Path(__file__).with_name("synthetic_boreholes.csv")
    generate_dataset(target)
    print(f"Wrote synthetic dataset to {target}")
