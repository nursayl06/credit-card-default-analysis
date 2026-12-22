# Check Fewer, Save More: Finding Credit Card Clients Who Will Not Pay

Final project · Introduction to Data Science (ANL6301) · IITU · student ID 37375

**Question:** which signs help a bank find clients who will not pay their credit card next month, so the bank loses less money and avoids extra checks?
**Stakeholder:** the bank's collection team, which decides which clients to contact or check before the next payment.
**Unit of analysis:** one row = one credit card client. **Target:** `default` = 1 if the client did not pay in the month after September 2005.

## Results at a glance

- **30,000 clients**, 22.1% did not pay next month (95% CI 21.7%–22.6%).
- **Strongest signal:** clients who were late last month did not pay in 50.3% of cases vs 13.8% for others (risk ratio 3.6, p < 0.001).
- **Credit limit:** non-paying clients have a 30% lower limit at the same age, sex, education and marital status.
- **Sex and education** barely matter (Cramér's V 0.04 and 0.07).
- **Checking clients:** with the same number of checks (10.4% of clients), the simple rule "2+ months late now" finds 32.4% of non-paying clients vs 10.4% for random checks. Logistic regression and a decision tree reach ROC-AUC 0.75.

| Payment status vs non-payment | ROC curves on the test set |
|:---:|:---:|
| ![Payment status](reports/figures/03_pay_status.png) | ![ROC](reports/figures/13_roc.png) |

**Tools:** Python, pandas, NumPy, SciPy, statsmodels, scikit-learn (Pipeline, logistic regression, decision tree), matplotlib, seaborn, Jupyter, python-pptx.
**Methods:** data profiling and cleaning with `assert` data tests, feature engineering, confidence intervals and bootstrap, chi-square / Welch t-test / Mann–Whitney, regression, classification with a leakage-free pipeline and a stratified train/test split.

## Data

- **Source:** [Default of Credit Card Clients](https://archive.ics.uci.edu/dataset/350/default+of+credit+card+clients), UCI Machine Learning Repository (Yeh & Lien, 2009). Licence CC BY 4.0.
- **Period:** one bank in Taiwan, April–September 2005; 30,000 clients × 25 columns.
- **Downloaded from UCI on:** 26.11.2026 (file date inside the UCI zip: 22.05.2023)
- **File:** `data/raw/default of credit card clients.xls` (never changed by the code).
  SHA-256: `30c6be3abd8dcfd3e6096c828bad8c2f011238620f5369220bd60cfc82700933`
- If the file is missing: download the zip from the UCI page above and put the `.xls` file into `data/raw/`.
- To check that the raw file is the same (run from the project folder; the result must equal the SHA-256 above):

```text
python -c "import hashlib, pathlib; print(hashlib.sha256(pathlib.Path('data/raw/default of credit card clients.xls').read_bytes()).hexdigest())"
```

## How to run

From the project folder (Python 3.13):

```text
python -m venv .venv
.venv\Scripts\activate            (Windows)
source .venv/bin/activate          (macOS / Linux)
pip install -r requirements.txt
jupyter notebook
```

Open the notebooks in `notebooks/` **in this order** and run each with `Kernel → Restart & Run All`:

| Notebook | What it does | Reads | Writes |
|:---|:---|:---|:---|
| `01_ingest_profile` | import, data dictionary, profiling | raw `.xls` | – |
| `02_clean` | 6 cleaning steps, before/after table, data tests (`assert`) | raw `.xls` | `data/processed/credit_clean.parquet` |
| `03_transform_eda` | features, groupby, pivot table, EDA charts | `credit_clean.parquet` | `credit_features.parquet`, figures 01–07 |
| `04_inference_tests` | confidence intervals, bootstrap, tests H1–H3 | `credit_features.parquet` | figures 08–10, `reports/tables/hypothesis_tests.csv` |
| `05_models` | regression, check rules, classification | `credit_features.parquet` | figures 11–13, `reports/tables/*.csv` |
| `06_presentation` | slide charts with Russian labels and the slide deck (no new analysis) | `credit_features.parquet`, `reports/tables/numbers_04.csv`, `numbers_05.csv` | `reports/figures/presentation/`, `dashboard/slide_numbers.json`, `dashboard/presentation_37375.pptx` |

Or run all six at once, on any system, from the project folder. Each notebook gets a fresh kernel and its outputs are saved:

```text
python src/run_notebooks.py
```

Paths are built with `pathlib` from the project folder (`src/utils.py`). One seed, `SEED = 42`, is used for `random`, NumPy, the train/test split, the samples, the bootstrap and the models.

## Decisions about the data

These choices are not automatic, so they are written down here.

**Cleaning (`02_clean`)**
1. `PAY_0` renamed to `PAY_1`, so the six months are `PAY_1 … PAY_6`; the target renamed to `default`.
2. Unknown codes are grouped as "other": `EDUCATION` 0, 5, 6 → 4; `MARRIAGE` 0 → 3 (399 values). Readable labels `sex`, `education`, `marriage` are added with the type `category`.
3. **No rows are deleted.** `ID` is unique. 35 rows repeat another row except `ID`; most of them are clients with no activity (all bills and payments 0) and the same round limit and age, so they are kept as real clients.
4. No missing values in the file.
5. Credit limits above the IQR fence (525,000 NT$, 167 clients) are **flagged** (`limit_outlier`), not deleted: they are real clients, and the main comparison hardly changes without them.
6. 590 negative September bills are kept (probably overpayments); in the money scenario they count as 0 debt.
7. Codes −2 and 0 in `PAY_*` are not described by the source and are kept as they are. Code 1 almost never appears before September, so September is the main month.

**Features (`03_transform_eda`):** `n_late` (late months out of 6), `late_last` (late last month), `util` (bill / limit), `log_limit`, `loss` (September bill, negatives = 0), and groups made with `cut` / `qcut`. One table only, so no join is needed.

**Banned from the classifier (leakage):** `default` (the target), `ID`, `loss` (built for the money scenario), and any target encoding. Preprocessing is inside a scikit-learn `Pipeline`.

**Split:** one stratified split, 70% train / 30% test, made before any model. The rule for the money scenario is chosen on the training part and checked once on the test part.

**Money scenario:** one check = 7,500 NT$ and prevents 70% of the loss (study values from Klosterman, 2021, ch. 7). These are **not** real bank numbers; with a real cost the bank can recalculate with the same formula.

## Presentation

`dashboard/presentation_37375.pptx` (13 slides, Russian). A static deck cannot have a filter, so the segment slide shows three fixed views instead: all clients / limit ≤ 100 thousand / limit > 100 thousand. Every number on the slides is read from `dashboard/slide_numbers.json`, which notebook `06` builds from the tables saved by `04` and `05`, so the slides match the report after every Run All.

## Main numbers

Generated on Restart & Run All (the date of the last run is written at the top of the file): see **`reports/summary.md`**. It is written by notebook `05_models` (with numbers saved by `04_inference_tests`), so do not edit it by hand.

## Project structure

```
credit-card-default-analysis/
├── README.md
├── requirements.txt
├── .gitignore
├── data/
│   ├── raw/           # original .xls, never overwritten
│   └── processed/     # written only by notebooks 02 and 03
├── notebooks/         # 01 … 06, run in order
├── dashboard/         # presentation_37375.pptx + slide_numbers.json, made by notebook 06
├── src/
│   ├── utils.py           # paths, seed, column lists, plot style, helpers
│   ├── build_presentation.py  # builds the .pptx from slide_numbers.json (python-pptx)
│   └── run_notebooks.py   # runs notebooks 01 … 06 in order
└── reports/
    ├── figures/           # all charts, saved by the code (presentation/ = slide charts)
    ├── tables/            # test and model tables, saved by the code
    ├── summary.md         # main numbers, written by notebook 05
    └── coverage_map.md    # course topics → notebook cells
```

## Use of AI

Claude (Anthropic) was used as an assistant: help with Python syntax and chart code, review of the notebooks against the course lectures, splitting the analysis into five notebooks, and the code for the presentation (notebook 06 and `src/build_presentation.py`). The dataset, the research question, the hypotheses and the choice of methods are my own; I ran every notebook and checked the results.
