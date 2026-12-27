---
'@office-kit/xlsx': patch
---

fix: line feeds and tabs in a cell's text are written literally instead of as `_x000A_` / `_x0009_` ([#323](https://github.com/office-kit/xlsx/issues/323)). Excel decodes both forms, but openpyxl, pandas and other readers showed the code in the cell. Carriage returns are still written as `_x000D_`, because XML parsers turn a literal one into a line feed.
