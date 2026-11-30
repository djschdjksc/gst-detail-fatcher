# GST AutoPilot Pro (gst-detail-fatcher)

An advanced PyQt6 + SQLite desktop application for fetching, scanning, managing, and enriching Indian GST taxpayer details.

## Features
- **Main Data Panel (SQLite)**: Persistent `gst_data.db` storage with Excel-style column header filters, real-time search, pagination, row/cell selection, Edit/Add/Delete, Excel export, and customizable Print/PDF column selection.
- **Auto Pin Code, District & State Extraction**: Automatically parses 6-digit PIN code, District, and State from Principal Address (with free India Post PIN API fallback).
- **Bulk Excel Scanner**: Scans all sheets and cells of multiple `.xlsx` / `.xlsm` / `.xls` / `.csv` files for 15-character GSTINs and highlights duplicates already present in SQLite in **RED**.
- **GST Portal Fetcher**: Selenium-driven GST portal lookup with manual CAPTCHA support and instant SQLite saving.
- **Auto Contact No Finder**: Multi-source B2B contact lookup via Google Business/Maps (headless Chrome), IndiaMART, Justdial, and DuckDuckGo Search + 10-digit RegEx.

## Quick Start
```bash
pip install -r requirements.txt
python main_app.py
```
Or run `run_app.bat` on Windows.
