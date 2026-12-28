# Test documents

Third-party test documents used by the corpus pass (`WordDocumentRandomAccess.Tests -- --corpus <list>`).
They are deliberately hard: edge cases, broken packages, fuzzer crash files, encrypted files, 5,000
nested tables. Every one must open or fail with a clear error — never crash the process.

| Folder | Source | Commit | License |
|---|---|---|---|
| `libreoffice/` | LibreOffice core, `sw/qa/**` + `writerfilter/qa` (.docx .doc .rtf .odt .ott .fodt .txt …) | 504dd9168724bd5bbf471d934f9dc0c65a5259bc | MPL 2.0 (`libreoffice/COPYING.MPL`) |
| `apache-poi/` | Apache POI, `test-data/document` (.docx/.docm/.dotx/.doc) | 07f1631dd66f647aacf2f43e3f408fe033aac4d0 | Apache 2.0 (`apache-poi/LICENSE`, `apache-poi/NOTICE`) |
| `apache-tika/` | Apache Tika, `**/test-documents` (.rtf .doc .odt .txt .mhtml) | b29fe172e0fa11cb15d3086771d880998b4c7ea0 | Apache 2.0 (`apache-tika/LICENSE`, `apache-tika/NOTICE`) |
| `odt-charts/` | Our own: one LibreOffice-made Writer chart per chart class (`scripts/make-odt-charts.py`, LibreOffice UNO) | - | same as this repo |
| `word-frames/` | Our own: framed paragraphs in headers and footers (`scripts/make-frame-cases.py`), saved as .doc and .rtf by Word 16 (`scripts/word-frame-formats-probe.ps1`) | - | same as this repo |
| `paged-float/beside/` | Our own: paragraphs, tables and columns beside a floating picture (compatibility mode 15); their lines in LibreOffice 24.2.7, and in Word 16 for most, are in `paged-view/playwright/beside-lines.json` | - | same as this repo |
| `paged-float/across-from-page-v1.docx` | Our own: seven pictures in lines of their own in a page's second newspaper column, placed sideways from the margin, the page and the column; LibreOffice's places are in `paged-view/playwright/besideCheck.mjs` | - | same as this repo |
| `paged-sections/` | Our own: a paragraph or table that goes on to a page of a continuous section with narrower or wider text | - | same as this repo |

Files are unmodified copies; LibreOffice keeps its source folder layout.
