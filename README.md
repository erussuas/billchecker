# Bill Completeness Checker

Identifies **missing** and **misrouted** bills by comparing EnergyCap exports (R-03, R-11) against a GEM emissions export.

Built with [Streamlit](https://streamlit.io).

---

## What it does

### Missing bills
For each electricity and natural gas meter, the tool calculates the expected billing range and flags every month with no bill in R-11.

- **High priority** — GEM also carries an estimate for that meter/month (strong evidence a real bill exists somewhere).
- **Medium priority** — gap found in R-11, no GEM signal.

Non-monthly commodities (diesel, propane, fuel oil, etc.) are listed separately for manual review — the monthly gap rule is not applied to them.

### Misrouted bills
Three checks:
1. Account number in R-11 differs from R-03 for the same meter.
2. Same account number appears billed to more than one site.
3. GEM has an emissions entry for a meter/month where R-11 has no bill (possible bill entered under a different account).

---

## Setup

### 1. Clone the repo
```bash
git clone https://github.com/your-org/bill-completeness-checker.git
cd bill-completeness-checker
```

### 2. Create a virtual environment (recommended)
```bash
python -m venv .venv
source .venv/bin/activate        # macOS/Linux
.venv\Scripts\activate           # Windows
```

### 3. Install dependencies
```bash
pip install -r requirements.txt
```

### 4. Run the app
```bash
streamlit run app.py
```

The app opens at `http://localhost:8501`.

---

## Deploy to Streamlit Community Cloud

1. Push this repo to GitHub (public or private).
2. Go to [share.streamlit.io](https://share.streamlit.io) and click **New app**.
3. Select your repo, branch `main`, and set the main file to `app.py`.
4. Click **Deploy** — no extra configuration needed.

---

## Input files

| File | Format | Required | Key columns detected |
|------|--------|----------|----------------------|
| R-03 | CSV or Excel | Yes | Meter Code, Account, Site, Start Date, End Date |
| R-11 | CSV or Excel | Yes | Meter Code, Account, Site, Commodity, Bill Start, Bill End |
| GEM  | CSV or Excel | No | SAN / Meter Code, Month / Period, Quantity / MWh |

Column detection is fuzzy — exact names don't need to match as long as they're recognisable (e.g. "Meter Code", "MeterCode", "meter_code", "Meter ID" all work).

---

## Output

Each tab has a **Download Excel** button that exports the filtered results:

| Tab | File |
|-----|------|
| Missing Bills | `missing_bills.xlsx` |
| Misrouted Bills | `misrouted_bills.xlsx` |
| Other Fuels | `other_fuel_meters.xlsx` |

---

## Project structure

```
bill-completeness-checker/
├── app.py            # Main Streamlit application
├── requirements.txt  # Python dependencies
└── README.md         # This file
```
