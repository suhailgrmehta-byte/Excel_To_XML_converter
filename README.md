# Enterprise GST Purchase Automation for Excel → Tally Prime

This repository now contains a production-oriented blueprint and starter implementation for an **Excel 365 + VBA + Power Query + optional Python** automation system that converts **GSTR-2B inputs** into **Tally Prime XML imports**.

## Quick Start
1. Read `docs/IMPLEMENTATION_GUIDE.md`.
2. Create macro-enabled workbook `GST_Purchase_Automation.xlsm` using the sheet list from the guide.
3. Import VBA modules from `/vba` into VBA editor.
4. Create Power Query queries from `/powerquery/GSTR2B_Cleaning.m`.
5. (Optional) Set up Python engine from `/python`.
6. Test with sample files in `/samples`.

## Repository Structure
- `docs/IMPLEMENTATION_GUIDE.md` – end-to-end architecture, setup, testing, deployment.
- `vba/*.bas` – core VBA modules (import, validation, mapping, voucher, XML, logs, UI, backup).
- `powerquery/GSTR2B_Cleaning.m` – Power Query transform pipeline.
- `python/` – optional high-volume processing and fuzzy mapping engine.
- `xml/` – XML templates/schema notes.
- `samples/` – sample GSTR-2B, COA, and output templates.

## Notes
- Designed for **100,000+ invoice** batches via array-based processing, dictionaries, and chunking.
- Supports multi-company, multi-GSTIN, and multi-financial-year setup via config tables.
