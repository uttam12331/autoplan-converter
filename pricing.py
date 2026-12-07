"""Price one diamond piece from rate sheets.

rates.json maps each raw shape name to a list of sheet rows:
    {"ROUND": [{"cut": "VG", "clr": "VS1", "lo": 0.30, "hi": 0.39, "rate": 46}, ...],
     "S.MARQUISE": [...], ...}
A row's rate x 100 = price per carat. Piece value = round-half-even(ct x rate x 100).

Clarity rules (Round and fancy alike):
    IF                   -> VS1 rate
    SI2, SI1, VS2, VS1   -> VS2 rate
    I1, I2               -> SI1 rate
    I3                   -> average of the I1 and I2 rates
    anything else        -> its own rate

Weight band: the row whose lo..hi holds the weight; else a weight >= 2 ct uses the row
holding 2.0; else 0.78 < ct <= 0.95 uses the row holding 0.78 (then 0.72); else the
nearest row within 0.10 ct. No row -> no rate (value 0).
"""
import json
import math
from pathlib import Path

CLARITY_MAP = {"IF": "VS1", "SI2": "VS2", "SI1": "VS2", "VS2": "VS2", "VS1": "VS2",
               "I1": "SI1", "I2": "SI1"}
AVG_CLARITY = {"I3": ("I1", "I2")}
TWO_CT, LO_GAP, HI_GAP, SNAP = 2.0, 0.78, 0.95, 0.1


def round_half_even(x):
    t = math.floor(x)
    n = x - t
    return t + 1 if n > 0.5 else (t if n < 0.5 or t % 2 == 0 else t + 1)


def band_lookup(rows, ct):
    for e in rows:
        if e["lo"] <= ct <= e["hi"]:
            return e
    if ct >= TWO_CT:
        for e in rows:
            if e["lo"] <= TWO_CT <= e["hi"]:
                return e
    if LO_GAP < ct <= HI_GAP:
        for t in (LO_GAP, 0.72):
            for e in rows:
                if e["lo"] <= t <= e["hi"]:
                    return e
    best, dist = None, math.inf
    for e in rows:
        d = e["lo"] - ct if ct < e["lo"] else ct - e["hi"]
        if 0 < d <= SNAP and d < dist:
            best, dist = e, d
    return best


class RateSheets:
    def __init__(self, path):
        data = json.loads(Path(path).read_text(encoding="utf-8"))
        self.index = {}
        for shape, rows in data.items():
            by_key = {}
            for r in rows:
                by_key.setdefault((r["cut"], r["clr"]), []).append(r)
            self.index[shape.strip().upper()] = by_key

    def price(self, shape, cut, clarity, ct):
        """-> (rate per ct, value). (0, 0) when there is no rate."""
        by_key = self.index.get(shape.strip().upper())
        if by_key is None or ct <= 0:
            return 0, 0
        if clarity in AVG_CLARITY:
            found = [band_lookup(by_key.get((cut, c), []), ct) for c in AVG_CLARITY[clarity]]
            rates = [e["rate"] for e in found if e is not None and e["rate"]]
            rate = sum(rates) / len(rates) if len(rates) == len(found) else None
        else:
            e = band_lookup(by_key.get((cut, CLARITY_MAP.get(clarity, clarity)), []), ct)
            rate = None if e is None else e["rate"]
        if rate is None:
            return 0, 0
        return round(rate * 100, 6), round_half_even(ct * rate * 100)
