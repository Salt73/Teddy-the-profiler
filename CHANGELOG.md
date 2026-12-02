# Changelog

## 1.0.0 (2026-11-28)

First release of Teddy the Profiler 🧸

- Dark, cozy GUI with four themes, a progress bar and a colorful activity log
- Full distinct-value profile per column (NULL counted as a value) with percentages
- NULL + negatives check for chosen columns, listing negative values with counts
- Choose per column by clicking, Select all / Clear all, or typing names
- "Top 30" mode with a rolled-up "other" row
- Exact, read-only queries with `LOCKING ROW FOR ACCESS`; view-aware column types
- Warnings for huge tables, ID-like columns and Excel's row limit
- Resizable panels, wrapping text and scrollbars for small windows
- One-click desktop shortcut with the teddy icon (Windows)
- CSV saved to the Downloads folder, written safely via a temporary file
