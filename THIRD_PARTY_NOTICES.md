# Third-Party Notices

VN-Office is for internal, non-commercial use. The [project license](LICENSE) applies to original VN-Office code. Each third-party component retains its own terms. The OCR models include a non-commercial model.

Keep the applicable notices and [Apache License 2.0](docs/licenses/Apache-2.0.txt) with copies of the corresponding components. The [component license texts](docs/licenses/DEPENDENCIES.txt) include the MIT notices for React, Tiptap, the DOCX libraries and Rust spreadsheet dependencies, the Lucide and Mammoth notices and the Be Vietnam Pro font license (SIL OFL 1.1).

The Tauri API and Rust framework, PDF.js (Copyright 2024 Mozilla Foundation) and RxJS (Copyright (c) 2015-2018 Google, Inc., Netflix, Inc., Microsoft Corp. and contributors) are used under Apache-2.0. The [vendored emf-converter](src/engines/docx-engine/vendor/emf-converter/README.md) includes its own [license](src/engines/docx-engine/vendor/emf-converter/LICENSE) and a description of the WMF changes.

## GenOffice (`genspark-ai/genoffice`)

The relevant upstream NOTICE for the GenOffice code listed below reads

```text
GenOffice
Copyright 2026 Mainfunc, Inc.

This product includes software developed at Mainfunc, Inc.
```

The Vietnamese ribbon strings in [viStrings.ts](src/modules/xlsx/ribbon/viStrings.ts) were adapted from GenOffice Sheets. The following sections describe the local changes to the other imported components.

- **Component incorporated:** `apps/sheets/native/xlsx-engine` (embedded in `src-tauri/crates/xlsx-engine`)
- **License:** Apache License 2.0
- **Source:** https://github.com/genspark-ai/genoffice
- **Modifications:** Embedded as a local Rust library crate using its built-in `single-thread` feature, invoked directly via Tauri v2 commands without Electron or AI components.

## Underlying Rust Crates (in `xlsx-engine`)
- `calamine`, `ironcalc`, `cfb`, `quick-xml`, `roxmltree`, `zip`, `serde`, `serde_json`, `uuid`, `memchr`, `base64` are used under MIT. See the [license texts](docs/licenses/DEPENDENCIES.txt) for the individual notices.

## SheetJS (`xlsx` 0.20.3)
- Copyright (C) 2012-present SheetJS LLC. Licensed under Apache License 2.0.
- The [official tarball](https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz) is stored at `vendor/xlsx-0.20.3.tgz` and installed locally.
- Used for spreadsheet import and export, mail merge recipients and PDF export to XLSX.

## DOMPurify
- [DOMPurify](https://github.com/cure53/DOMPurify) by Cure53 and contributors, used under Apache License 2.0 to sanitize equations and mail merge previews.

## Univer (`@univerjs/*` 0.25.1)
- Copyright 2023-present DreamNum Co., Ltd.
- **License:** Apache License 2.0
- **Source:** https://github.com/dream-num/univer
- **Packages:** `@univerjs/core`, `@univerjs/engine-render`, `@univerjs/themes`, and free `@univerjs/preset-sheets-*` presets (`core`, `conditional-formatting`, `data-validation`, `drawing`, `filter`, `find-replace`, `note`, `sort`, `table`) with official `vi-VN` locales bundled offline.
- **Note:** Proprietary `@univerjs-pro/*` and `@univerjs/presets` meta-package are explicitly excluded.

## GenOffice DOCX Engine (`src/engines/`)
- **Components incorporated:** `packages/zip-gate`, `packages/docx-engine` (excluding Node-only `zip-splice.ts`), and a 7-file pure-TS helper subset from `packages/pptx-engine` (`chartex-build.ts`, `chart-workbook.ts`, `custgeom.ts`, `dgm-hier.ts`, `dgm-parts.ts`, `crc32.ts`, `xml-utils.ts`).
- **License:** Apache License 2.0
- **Source:** https://github.com/genspark-ai/genoffice
- **Modifications:** Rewritten internal workspace imports to relative paths inside `src/engines/`; removed `@genoffice/agent-core` dependency (replaced the 3 XML redaction namespace constants in `redact-constants.ts`); zero AI or Electron code.

## Supporting JS Libraries (for `docx-engine`)
- `fast-xml-parser` — MIT License
- `utif2` — MIT License
- `jszip` — MIT / GPL-3.0 dual license (MIT selected)

## GenOffice Shared UI & i18n Core (`src/ui-core/`)
- **Components incorporated:** `packages/i18n` (`index.ts`, `common-ribbon.ts`, `font-names.ts`) and non-AI primitives/CSS tokens from `packages/ui` (color picker, dropdown, find panel, ribbon collapse/edge-scroll/fit-motion, screentips, popover dismiss, measurement units, font list, wheel zoom).
- **License:** Apache License 2.0
- **Source:** https://github.com/genspark-ai/genoffice
- **Modifications:** Removed all AI/Electron/pptx-render components; rewrote `@genoffice/i18n` imports to relative `../i18n`.

## Offline Vietnamese OCR (`tesseract.js` & `tesseract-ocr`)
The [Tesseract.js](https://github.com/naptha/tesseract.js) and [Tesseract.js-core](https://github.com/naptha/tesseract.js-core) contributors provide the worker and LSTM WASM builds under Apache-2.0. These include the [Tesseract OCR engine](https://github.com/tesseract-ocr/tesseract) under Apache-2.0. The English and Vietnamese [trained data](https://github.com/tesseract-ocr/tessdata) are also under Apache-2.0.

The npm wrappers `@tesseract.js-data/eng` and `@tesseract.js-data/vie` (Balearica and contributors) declare MIT for the [packaging code](https://github.com/naptha/tessdata). [sync-ocr-assets.mjs](scripts/sync-ocr-assets.mjs) copies the compressed language data, worker and WASM builds into `public/ocr/` for local use.

## Offline Vietnamese ONNX OCR (`onnxruntime-web` + PaddleOCR + VieSVTR)
- **`onnxruntime-web`:** MIT License (https://github.com/microsoft/onnxruntime). Single-threaded WASM SIMD runtime bundled locally in `public/ocr/ort/`.
- **Text Detector (`det.onnx`):** `PaddlePaddle/PP-OCRv5_mobile_det_onnx` — Apache-2.0 License (https://huggingface.co/PaddlePaddle/PP-OCRv5_mobile_det_onnx).

### VieSVTR v7

**Tác giả** — MLCV Lab, University of Information Technology (VNU-HCM), 2026. [VieSVTR v7 trên Hugging Face](https://huggingface.co/ngocthua830/viesvtr) do `ngocthua830` đăng tải. VN-Office đặt tên tệp `weights/viesvtr_v7.onnx` là `public/ocr/paddle/rec_vi.onnx` để nhận dạng từng dòng chữ.

**CC-BY-NC-4.0** — [Creative Commons Attribution-NonCommercial 4.0 International](https://creativecommons.org/licenses/by-nc/4.0/). Mô hình này **không dùng thương mại**. VN-Office là dự án nội bộ, phi thương mại. Khi chia sẻ mô hình, hãy giữ tên tác giả, nguồn và liên kết giấy phép, đồng thời ghi rõ các thay đổi.

### Microsoft ONNX Runtime Web and Common

```text
MIT License

Copyright (c) Microsoft Corporation. All rights reserved.

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

## SenUI (`RinNguyens/senui`)
- **Components incorporated:** `src/components/sen/bronze-drum.tsx` (`BronzeDrum`), `src/components/sen/power-lines.tsx` (`PowerLines`), `src/components/sen/moon-phase.tsx` (`MoonPhase`), `src/components/sen/status-stamp.tsx` (`StatusStamp`), `src/components/sen/timeline.tsx` (`Timeline`), `src/components/sen/activity-rings.tsx` (`ActivityRings`)
- **License:** MIT License
- **Source:** https://github.com/RinNguyens/senui · https://senui.app
- The six components were integrated into the React/Vite application. The SenUI name and logo remain outside the MIT grant.

```text
MIT License

Copyright (c) 2026 Nguyễn Văn Rin

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.

The SenUI name and logo are not licensed under the MIT licence above.
```
