---
'@office-kit/xlsx': patch
---

perf(io): an image placed in several cells or sheets is stored in the file once. `saveWorkbook` and `workbookToBytes` used to write a copy of the bytes for every picture, so a list with a photo or logo on each row grew by the size of the image per row. Pictures share a part when they hold the same `Uint8Array`, which is what passing the same bytes to `loadImage` gives, and what `loadWorkbook` gives for pictures that share a part in the file.
