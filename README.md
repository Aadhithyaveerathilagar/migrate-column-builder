# Migrate Column Builder

A Streamlit web app that adds a **Migrate** (Yes/No dropdown) column to every sheet of a migration Excel file.

## What it does
- Adds a **Migrate** column as the first column on every data sheet
- Defaults every row to **Yes** — the customer unticks what they don't want
- Removes sheets that have no data rows
- Adds a **Summary** sheet with live COUNTIF totals
- Saves the result as `<filename>_for_customer.xlsx`

## Run locally
```
pip install -r requirements.txt
streamlit run streamlit_app.py
```

## Deploy
Deploy free on [Streamlit Community Cloud](https://share.streamlit.io).
