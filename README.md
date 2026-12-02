# Trade Dimensions Operations — Store Matching Automation Engine (Streamlit)

## Setup & Run

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Project Structure
- `app.py` — Streamlit UI & file processing workflow (`version:1.2`)
- `engine.py` — TDLINX matching (`R1`–`R13`), multi-tenant `R5_MULTI_TENANT_SAME_LOCATION` tag, `DUP` row exclusion, PO Box & ZIP-5 safeguards, deduplicated owner rows, and `Summary` sheet generator (`TRADE_TYPE`, `TRADE_CHANNEL`, `SUB_CHANNEL`)
- `style.css` & `static/style.css` — UI theme and layout styles
- `requirements.txt` — Python dependencies
