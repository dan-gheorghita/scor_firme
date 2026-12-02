# scor_firme.py

This script processes a multi‑sheet Excel file where each worksheet is named by a year (e.g., `2025`, `2024`) and contains firm‑level financial data. It:

1. **Identifies firms** by CUI (Romanian tax ID) across all year‑sheets, normalizing column headers (removing diacritics, case‑insensitive matching).
2. **Extracts key indicators** per year: revenue, assets, liabilities, profit/loss, current assets, employee count, etc.
3. **Computes derived metrics**: liquidity ratios, leverage, growth rates for turnover and margins, and weighted partial scores.
4. **Generates a new workbook** with three structured sheets:
   - **Scor** – A per‑firm summary showing the safety score (0–100), number of years with data, and an interpretation label (`Confortabilă`, `Atenție`, `Risc ridicat`, `Dificultate serioasă`), with conditional green/yellow/red cell coloring and an auto‑filter.
   - **Parametri** – Defines the scoring indicators, their weightings, and the threshold limits used for interpretation.
   - **Calcule** – Holds the raw calculated ratios and trends per firm per year, the final score formula (a weighted sum normalized by active indicators), and references to the *Parametri* sheet.

The script supports an optional output path (`-o`), warns if CUI values are stored as text rather than numbers, freezes header rows, sets column widths, and embeds Excel formulas that auto‑calculate when opened.