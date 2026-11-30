# XLSX Support Source

XLSX workbook parsing uses [`@e965/xlsx`](https://www.npmjs.com/package/@e965/xlsx), a browser-compatible SheetJS Community Edition distribution. Its publisher and public source are documented at <https://github.com/e965/sheetjs-npm-publisher>; the spreadsheet API reference is <https://docs.sheetjs.com/>.

The import reads stored cell values and formula expressions only. It does not calculate formulas. Date cells remain JavaScript `Date` values through the XLSX read/write path. Formula expressions are imported as text, not executable formulas; CSV exports containing formula-like text are blocked by the existing risk check.
