---
'@office-kit/xlsx': patch
---

fix: files written with `fflate` 0.8.4 open in LibreOffice, and archives of more than 65 535 entries save again. `^0.8.3` already resolved to 0.8.4 on a fresh install. That version leaves the data-descriptor flag out of the ZIP directory, which LibreOffice reports as a file that could not be loaded; the writer now sets it. It also writes ZIP64 records itself, which made ours throw `OpenXmlNotImplementedError`; ours are gone, so `fflate` 0.8.4 is now the minimum.
