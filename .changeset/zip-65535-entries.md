---
'@office-kit/xlsx': patch
---

fix: an archive with exactly 65 535 entries opens. That count is also the marker for ZIP64, so the reader looked for ZIP64 records, which such an archive does not have, and threw `OpenXmlIoError`.
