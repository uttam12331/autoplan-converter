# autoplan-converter

Converts diamond planning exports (`.exl` / `.txt`, one stone per file) into a single Excel
layout: one workbook per stone, plus one combined workbook for the whole folder. Every
piece is priced from your rate sheets, and labour, comments and totals are filled in.

## Setup

```
pip install -r requirements.txt
```

Python 3.9+. The only dependency is `openpyxl`.

## Usage

```
python convert.py INPUT_DIR --rates rates.json
python convert.py INPUT_DIR --rates rates.json --out out/ --template goal.xlsx
python convert.py INPUT_DIR --rates rates.json --rename LOT1             # LOT1-G1, LOT1-G2, ...
python convert.py INPUT_DIR --rates rates.json --rename LOT1 --start 51
```

| Option | Meaning |
|---|---|
| `INPUT_DIR` | Folder holding the `.exl` / `.txt` files. Files are read in G-number order (`…-G2`, `…-G10`). |
| `--rates` | Rate sheets JSON file (format below). Required. |
| `--out` | Output folder. Default: `output/<input folder name>`. |
| `--template` | Optional goal workbook. Its header style, column widths and theme are reused, and its sample rows are removed. Without it, a plain sheet with the same columns and styles is written. |
| `--rename LOT` | Names the stones `LOT-G1`, `LOT-G2`, … The number continues from the last run for that lot, which is saved in `numbers.json` (G51 after G50). |
| `--start N` | With `--rename`: the first G number to use. Default: the saved number + 1. |

Output: `<stone>.xlsx` for every stone, and `<input folder>-all.xlsx` with every stone.

## Input format

Each export file is CSV text with one header row. The columns used are:

`Stone Name, Rough Weight, SHape, WT, Pw, Cut, Color, Clarity, saw, UserName,
TD(%), TD(MM), Ratio, W, L, Table(%), Crown, Crown H(%), Pavil, Pavil D(%)`

* A row with a `WT` value is a **part** (piece). Rows without one are filler rows and are skipped.
* A file must hold exactly one stone (one `Stone Name` and one `Rough Weight`).
* **Plan:** consecutive parts whose saw names share a saw number (`Saw17-1`, `Saw17-2`,
  `Pie17-3` are plan 17). A part with an empty saw name is a plan on its own.
  A plan that exactly repeats an earlier plan in the same file is dropped.

## Rate sheets format (`rates.json`)

The file maps each raw shape name to its sheet rows:

```json
{
  "ROUND":      [{"cut": "VG", "clr": "VS2", "lo": 0.30, "hi": 0.39, "rate": 46}, ...],
  "S.MARQUISE": [...],
  "LEOOVAL":    [...]
}
```

* Price per carat = `rate × 100`. Piece value = round-half-even(`ct × rate × 100`), where `ct` is the polish weight `Pw`.
* A shape that is not in the file gets value 0.

**Weight band:**
1. The row whose `lo`–`hi` range holds the weight.
2. Otherwise, a weight of 2 ct or more uses the row holding 2.0.
3. Otherwise, 0.78 < ct ≤ 0.95 uses the row holding 0.78 (then 0.72).
4. Otherwise, the nearest row within 0.10 ct.
5. If none of these match, there is no rate.

**Clarity used for the rate** (Round and fancy alike):

| Piece clarity | Rate taken from |
|---|---|
| IF | VS1 |
| VS1, VS2, SI1, SI2 | VS2 |
| I1, I2 | SI1 |
| I3 | average of the I1 and I2 rates (both must exist) |
| anything else | its own clarity |

## Output layout

Columns: `PKT NO, RO WT, NET %, PART WT, POLISH, CUT, SHAPE, COL., PURITY, RAP, DISC.,
PRICE, TOTAL, F. TOTAL, OK, COMMENT, RATION, DEPTH, WIDTH, LENGTH, MM, TABPER,
CrownAngle, CrownHeight, PavilAngle, PavilDepth, Signer, SawName, 1, LABOUR`

* `PKT NO` and `RO WT` are filled on the stone's first row only.
* `NET %` is on each plan's first row: sum of the plan's polish weights ÷ rough weight × 100, to 2 decimals.
* Within a plan, parts are sorted by polish weight, heaviest first.
* `RAP` = price per carat, `PRICE` = piece value, `DISC.` = 0. The `OK` column is left empty.
* `TOTAL` and `F. TOTAL` are on each plan's last row.
  * `TOTAL` = sum of the plan's piece values.
  * `F. TOTAL` = `TOTAL` − the plan's labour.
* `LABOUR` per piece: Round 200, every other shape (fancy) 400.
* `SHAPE` codes:

  | Raw shape | Code |
  |---|---|
  | ROUND | RBC |
  | EMERALD 4STEP | EM |
  | S.MARQUISE | MQ |
  | LEOOVAL | OV |
  | LEOPEAR1 | PAN |
  | CU-LONG | CUS-L |
  | RADIANTB | RDNT |
  | any other | the raw name |

* `COMMENT`:
  * A fancy piece graded SI* gets `Push to VS`. If it is the plan's biggest piece, the comment is `Prefer if fancy can be pushed to VS` instead.
  * A piece with value 0 (no rate in the sheet) gets `No rate in sheet`.
* Two blank rows separate plans, and stones in the combined file. Column `1` holds 1 on every row.

## Privacy

No planning files, rate sheets or output are kept in this repository. `.gitignore` excludes
them, so keep your data next to the script without committing it.
