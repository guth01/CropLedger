# CropLedger: updating the product catalogue from a farmer extract

This tool updates `Product Details XL` (the store catalogue) from `Farmer Extract XL` (a supplier delivery):

| Catalogue field | Rule |
|---|---|
| `price` (sale price) | overwritten with farmer **Sale Price** |
| `mrp_price` | overwritten with farmer **MRP** |
| `stock` | increased by the delivered quantity, counted in packs of the matched variant |
| everything else | unchanged (verified by a test that compares every cell) |

Each run writes two files to `output/`:

1. **`Product Details XL - Updated.xlsx`**: the catalogue with only the changed cells edited. Each changed cell is lightly highlighted and has a comment giving the old value and the farmer row it came from.
2. **`Update Report.xlsx`**: the audit trail:
   - **Summary**: counts, which matching method was used, and LLM status
   - **Match Details**: one row per farmer item, with the decision, method, confidence, top candidates, LLM reason and notes
   - **Update Log**: every field written, old → new
   - **Review Required**: ambiguous matches that were *not* applied, with candidates and how to resolve them
   - **Unmatched Products**: items not in the catalogue, ready to be added as new products
   - **Data Issues**: missing or invalid values and inconsistencies in either file, by severity

---

## Just want to see the result?

You don't need to run anything. The results are already in the repo:

- [`output/Product Details XL - Updated.xlsx`](output/) is the updated catalogue. Changed cells are **highlighted yellow**, and hovering over one shows its old value. The changes are in rows **89, 517, 522 and 527**.
- [`output/Update Report.xlsx`](output/) explains every decision. Start with the **Summary** and **Match Details** tabs.

---

## How to run it (step by step)

### Step 1: Requirements
- **Python 3.10 or newer.** Check with `python --version`. If it isn't installed, get it from [python.org](https://www.python.org/downloads/) and tick **"Add Python to PATH"** during installation.
- No API key is needed. Without one, the tool runs rules-only (see Step 6).

### Step 2: Get the code and open a terminal in it
```bash
git clone https://github.com/guth01/CropLedger.git
cd CropLedger
```
Or download the ZIP from GitHub (**Code → Download ZIP**), unzip it, and open a terminal in that folder.

> On Windows: open the folder in File Explorer, click the address bar, type `cmd`, and press Enter.

### Step 3: Install the libraries (one time)
```bash
pip install -r requirements.txt
```

### Step 4: Run the update
```bash
python update_catalogue.py
```
It reads both Excel files (paths are set in `config.yaml`) and prints one line per farmer product:
```
UPDATED   Yellow Capsicum   -> Yellow Capsicum - Natural [250 gm, row 517]  (rule)
REVIEW    Rose Apple        -> Rose Apple/Panneer - Natural  (rule)
UNMATCHED Beetroot Ooty
Updated 4 | Review 1 | Unmatched 4 | Skipped 0
```

### Step 5: Look at the output
Open the `output/` folder:

| File / tab | What it shows |
|---|---|
| `Product Details XL - Updated.xlsx` | The updated catalogue. Yellow cells changed; hover over one for its old value |
| `Update Report.xlsx` → **Summary** | Totals: updated, review, unmatched, data issues |
| → **Match Details** | Every farmer row: what it matched, how (rule or Gemini), confidence, reason |
| → **Update Log** | Every cell written, old → new |
| → **Review Required** | Uncertain matches that were **not** applied, with suggestions |
| → **Unmatched Products** | Farmer products that are not in the catalogue |
| → **Data Issues** | Missing or invalid values and inconsistencies |

### Step 6 (optional): Turn on Gemini
1. Get a free key at [Google AI Studio](https://aistudio.google.com/apikey).
2. Copy `.env.example` to a new file named `.env`, and replace `your-key-here` with your key.
3. Run `python update_catalogue.py` again. The summary line will say `LLM: enabled`.

Gemini is only consulted for rows the rules can't settle. On the supplied file the updates are the same either way, and Gemini adds a reason for each rejected match (see the demo in Step 8 for where it changes the outcome).

### Step 7: Run the tests
```bash
python -m pytest -q
```
Expected result: **`13 passed`** (about 15 seconds). The tests check:
- the known traps: capsicum size, Beetroot vs Kanji drink, Palak vs Baby Spinach
- that every cell other than price, MRP and stock is unchanged
- messy input: typos, reordered or renamed columns, text in number columns, missing prices
- the double-counting guard, and that a file locked by Excel is left intact
- the Gemini safeguards, using a fake Gemini so no key is needed

### Step 8 (optional): Try the harder demo file
```bash
python update_catalogue.py --farmer samples/demo_farmer_extract.xlsx --out-dir output/demo
```
The demo has Hindi names, typos and tricky cases; results go to `output/demo/`. Add `--no-llm` to see which rows Gemini resolves.

### All options

| Command | What it does |
|---|---|
| `python update_catalogue.py` | Normal run, using the paths in `config.yaml` |
| `... --farmer "file.xlsx"` | Use a different farmer extract |
| `... --products "file.xlsx"` | Use a different catalogue |
| `... --out-dir folder` | Write results somewhere else |
| `... --dry-run` | Preview: writes the report only, not the catalogue |
| `... --no-llm` | Rules only, even if a Gemini key is set |
| `... --force` | Allow re-applying an extract (see below) |
| `... -v` | Detailed log (also saved to `output/run.log`) |

### Troubleshooting

| Message | Cause and fix |
|---|---|
| `Cannot write '...': it is open in another program` | Close the output file in Excel and run again (Windows locks open files). The previous output is left intact |
| `already contains the stock from ...` | You passed an *already updated* catalogue with the same farmer file. That would add the stock twice, so it's blocked. Use the original catalogue, or `--force` if it's really intended |
| `required column(s) [...] not found` | A header in your file has a name the tool doesn't know. Add it to the alias list in `config.yaml` |
| `'python' is not recognized` | Python isn't on PATH. Reinstall with "Add Python to PATH" ticked, or try `py` instead of `python` |
| `LLM: disabled (no GEMINI_API_KEY ...)` | Not an error: the tool runs rules-only. See Step 6 to enable Gemini |

---

## Approach

```
read & validate ─► normalise ─► rule matching ─┬─ confident ───────────────────────────┐
                                               └─ uncertain ─► Gemini: alternate names │
                                                               ─► re-score (rules)     │
                                                               ─► Gemini: pick one of  │
                                                                  the shortlisted      │
                                                                  candidates or none   │
                                                                                       ▼
                         report ◄─ apply to a copy ◄─ verify (pack size, prices, duplicates)
```

### 1. Reading and validation (`excel_io.py`)
- **Columns are found by header name**, using alias lists in `config.yaml`. Reordered or renamed columns ("Delivered Qnty" vs "Delivered Quantity") still work. A missing required column stops the run with a clear message.
- The inputs are xlsx files with an `.xls` extension. The tool detects the real format, and genuine legacy `.xls` files are read through `xlrd`.
- **Values are cleaned:** `₹ 1,250`, blanks, `NA` and text in number columns are handled. Each problem is recorded, and nothing crashes.
- **Consistency checks:**
  - delivered > ordered, and short deliveries
  - `Count of Pack` that disagrees with Delivered / Pack Size (the computed value is used)
  - a size in the name that disagrees with the pack size (e.g. "Cauliflower, 1 pc")
  - sale price above MRP; sale price per unit below cost price; zero or negative values
  - a delivery that isn't a whole number of packs
- **Catalogue checks** (reported, never "fixed"):
  - duplicate `product_id` (20 rows) and `item_code` (2 rows). Because of these duplicates, rows are identified by their **position** in the sheet, not by ID.
  - existing price > MRP
  - an unusual unit (`250gm`)

### 2. Normalisation (`normalize.py`)
- **Product names** are split into a core name and qualifiers:
  - `Raw Banana (For Curry) - Natural` → core `raw banana`, qualifier `curry`
  - `Palak / Spinach - Natural` → aliases `palak`, `spinach`
- **Filler words** (`natural`, `organic`, `fresh`, ...) are removed.
- **Units** are converted to base amounts (`0.25 kg` = `250 gm`, `1 ltr` = `1000 ml`), so pack sizes can be compared across units.

### 3. Rule-based matching (`matcher.py`)
Every farmer item is scored against every catalogue product (0–1):

- **Word-level fuzzy matching.** Typos and plurals are handled ("Yelow" → "yellow"), and word order is ignored ("Spinach Palak").
- **Precision-weighted F-score.** Every word in the catalogue name must be explained by the farmer name. Extra farmer words such as an origin ("Ooty") or "Green" are penalised less. As a result, *Yellow* Capsicum ≠ *Red* Capsicum, and Palak ≠ *Baby* Spinach.
- **Synonyms** come from config (palak↔spinach, gobi↔cauliflower, pudina↔mint, …).
- **Weak words** such as "leaves" or "seeds" count less, so "Mint Leaves" is not pulled towards "Mango Leaves".
- **Bracket and qualifier words** are weak evidence only, so "Kanji Drink **(Beetroot)**" can never be auto-matched to fresh beetroot.
- **Category agreement** adds a small bonus, and a clear mismatch adds a penalty.

A match is **automatic** only when the score is ≥ 0.85 **and** the runner-up is at least 0.10 behind it.

### 4. Gemini for uncertain cases (`llm.py`, optional)
Only rows that the rules could not settle go to Gemini. Two batched calls are made per run:
1. **Alternate names:** e.g. Hindi or regional names ("phool gobhi"). These only *widen the candidate search*. A suggested name can itself be wrong ("banana" → "raw banana"), so it never decides a match on its own.
2. **Choosing between candidates:** for each remaining row, Gemini sees the farmer item and the rule-retrieved shortlist. It answers in strict JSON: candidate number or 0, confidence, and a one-line reason.

**Guardrails:**
- The LLM never sets prices or stock.
- It can only choose from the list we send, and out-of-range answers are discarded.
- An answer is applied only at confidence ≥ 0.80 *and* after the same pack-size check as rule matches. Lower confidence → Review Required, with the LLM's reason shown.
- Answers are cached (`output/.llm_cache.json`), so re-runs are reproducible and free.
- With no key, or on any API or JSON failure, the tool falls back to rules-only and flags more rows for review. The run never fails because of the LLM.

### 5. Verification (`pipeline.verify`)
A product match is turned into the exact **catalogue row** by comparing pack sizes:

- **Yellow Capsicum** in 0.25 kg packs → the **250 gm** row, not the 500 gm row.
- **Papaya** in 1 kg packs → the per-piece row described as "950 - 1050 gm" (≈ 1 kg). This approximate-weight match can be switched off in config.
- **Rose Apple** in 0.25 kg packs → the catalogue only has 500 gm and 1 kg, so the row goes to **review** and nothing is guessed.
- A unit conflict, a non-whole pack count, sale price > MRP, or two farmer rows with different prices for the same catalogue row → **review**.

### 6. Applying the updates
- Updates are written into a **copy** of the original workbook, so formatting, filters, other columns and other sheets are preserved. **The input files are never modified.**
- **Stock** is increased by `Delivered / Pack Size` packs (`stock_mode: packs`). The catalogue counts stock per sellable variant: 2 kg of capsicum in 250 g packs is +8 units of the 250 g product, not +2. Set `stock_mode: delivered_qty` to add the raw delivered quantity instead.
- **Double-counting guard:** each output workbook records a fingerprint of the farmer extract it contains (in its document properties). Feeding an updated catalogue the same extract again is refused unless `--force` is given. Re-running from the original catalogue is always safe.

### Handling review items without code changes
Add a line to `overrides.csv` and re-run:

```csv
farmer_product_name,action,item_code,note
Rose Apple,match,SUDH1234567890,new 250 g variant created
Mint Leaves,unmatched,,not stocked
Lettuce Green,skip,,ignore this week
```

---

## Results on the supplied files

Rules-only and Gemini-assisted runs give the same updates. With Gemini on, the 4 unmatched rows also get a reason a manager can read, e.g. *"Only beetroot drinks and cucumber are listed, not fresh beetroot."* This costs 2 API calls per run, and 0 when the cache already has the answers.

| Farmer item | Result | Catalogue row | Change |
|---|---|---|---|
| Palak | Updated | Palak / Spinach - Natural (1 Bundle) | stock 990 → 1035 |
| Yellow Capsicum | Updated | Yellow Capsicum - Natural (250 gm) | price 69 → 55, MRP 70 → 55, stock 0 → 8 |
| Raw Banana | Updated | Raw Banana (For Curry) - Natural | price 25 → 21, stock 1 → 5 |
| Papaya | Updated | Papaya (1 Piece, 950–1050 gm) | stock 3 → 8 |
| Rose Apple | **Review** | Rose Apple/Panneer exists, but there is no 250 gm row | — |
| Beetroot Ooty | **Unmatched** | (the only "beetroot" is a Kanji drink, correctly rejected) | — |
| Cauliflower, Lettuce Green, Mint Leaves | **Unmatched** | not in the catalogue | — |

Data issues reported: short deliveries for Palak (45/50) and Raw Banana (4/5), plus catalogue-side duplicates and anomalies.

---

## Demo: a harder extract

`samples/demo_farmer_extract.xlsx` (built by `samples/make_demo_extract.py`) contains 13 rows that exercise every matching path:

```bash
python update_catalogue.py --farmer samples/demo_farmer_extract.xlsx --out-dir output/demo
```

| Farmer name | Result | How |
|---|---|---|
| Shimla Mirch Peeli (0.25 kg) | Yellow Capsicum, **250 gm** row | Gemini: Hindi name + colour |
| Papita / Tamatar Desi | Papaya / Desi Native Tomatoes (1 kg) | Gemini: Hindi names |
| Dhaniya Patta (0.1 kg) | Tender Coriander **Leaves** 100 gm, not Coriander *Powder* | Gemini + form check |
| Yelow Capsicum (0.5 kg) | Yellow Capsicum, **500 gm** row | rules: typo |
| Spinach Palak / Kela Kaccha / Malabar Spinach | Palak, Raw Banana, Malbar Spinach | rules: word order, synonyms, spelling |
| A2 Cow Milk (1 ltr) | Desi Cow Fresh A2 Milk, 1 ltr row | rules (the "Single Desi Cow" listing is clearly second) |
| Banana | **Review**: several banana varieties | Gemini confidence capped |
| Red Capsicum | **Review**: sale price 70 > MRP 65 | validation |
| Broccoli (0.25 kg) | **Review**: catalogue only has 350 gm | pack-size check |
| Beetroot Ooty | **Unmatched**: only a beetroot drink exists | Gemini rejects |

Without Gemini (`--no-llm`), the Hindi-name rows go to review or unmatched instead of being updated. The AI therefore increases automation without lowering accuracy.

## Project layout

```
update_catalogue.py      command-line entry point
config.yaml              column aliases, thresholds, synonyms, units, LLM settings
overrides.csv            manual decisions (applied before any matching)
catalogue_sync/
  excel_io.py            workbook loading, header detection, validation
  normalize.py           text / number / unit normalisation
  matcher.py             scoring, ranking, pack-size resolution
  llm.py                 Gemini client: batching, JSON schema, cache, guardrails
  pipeline.py            orchestration: match → verify → apply
  report.py              audit workbook
samples/                 harder demo extract + generator script
tests/                   pytest suite (matching traps, cell-level preservation, dirty data, LLM stubs)
```

**Tools:** Python 3.11, openpyxl (cell-level editing that keeps formatting), RapidFuzz (fuzzy string matching), PyYAML, google-genai (Gemini, structured JSON output), pytest.

## Reusing the tool on new files
- A new extract or catalogue: pass `--farmer` / `--products`, or edit `paths` in `config.yaml`.
- Renamed columns: add the new header text to the alias list in `config.yaml`.
- A new unit, synonym or category: edit `config.yaml`. No code changes are needed.
- Matching that is too strict or too loose: tune `matching:` thresholds, and use `--dry-run` to preview.
