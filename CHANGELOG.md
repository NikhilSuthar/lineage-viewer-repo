# Changelog

## 1.0.0
- Excel lineage template (only the `Lineage` sheet is required) with growing dropdowns and row checks.
- `lineage_build.py`: validates the workbook, auto-creates tables / columns / layers / relationships from lineage,
  writes one self-contained offline HTML; interactive workbook picker; `--fill` enrichment copy; logo embedding.
- Viewer: column-level lineage with layer swimlanes, model (ERD) with crow's-foot relationships and group frames,
  trace upstream / downstream with depth and isolate, filters, grid, checks, minimap,
  exports to SVG / PNG / CSV / DBML (model, or model + lineage).
