# Third-Party Notices

This project (`VN-Office`) incorporates open-source components under permissive licenses:

## GenOffice (`genspark-ai/genoffice`)
- **Component incorporated:** `apps/sheets/native/xlsx-engine` (embedded in `src-tauri/crates/xlsx-engine`)
- **License:** Apache License 2.0
- **Source:** https://github.com/genspark-ai/genoffice
- **Modifications:** Embedded as a local Rust library crate using its built-in `single-thread` feature, invoked directly via Tauri v2 commands without Electron or AI components.

## Underlying Rust Crates (in `xlsx-engine`)
- `calamine`, `ironcalc`, `cfb`, `quick-xml`, `roxmltree`, `zip`, `serde`, `serde_json`, `uuid`, `memchr`, `base64` — MIT / Apache-2.0 licensed.

## SheetJS (`xlsx`)
- **License:** Apache License 2.0
- Used strictly inside the lazy-loaded `src/modules/xlsx/` chunk for client-side `.xlsx` import/export and browser preview fallback.

## Univer (`@univerjs/*` 0.25.1)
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
- **Packages:** `tesseract.js` (Apache-2.0), `@tesseract.js-data/vie`, `@tesseract.js-data/eng` (Apache-2.0 tessdata trained models)
- **Source:** https://github.com/naptha/tesseract.js and https://github.com/tesseract-ocr/tessdata
- **Note:** Worker script, LSTM WASM core, and language data files (`vie.traineddata.gz`, `eng.traineddata.gz`) are copied into `public/ocr/` and served strictly locally with zero CDN requests. Used as fallback OCR engine.

## Offline Vietnamese ONNX OCR (`onnxruntime-web` + PaddleOCR + VieSVTR)
- **`onnxruntime-web`:** MIT License (https://github.com/microsoft/onnxruntime). Single-threaded WASM SIMD runtime bundled locally in `public/ocr/ort/`.
- **Text Detector (`det.onnx`):** `PaddlePaddle/PP-OCRv5_mobile_det_onnx` — Apache-2.0 License (https://huggingface.co/PaddlePaddle/PP-OCRv5_mobile_det_onnx).
- **Vietnamese Text-Line Recognizer (`rec_vi.onnx`):** `ngocthua830/viesvtr` (`viesvtr_v7.onnx`, 229-char VietOCR CTC vocab) — **CC-BY-NC-4.0** (https://huggingface.co/ngocthua830/viesvtr, MLCV lab — UIT). Note: Non-commercial license — verify before commercial redistribution.

## SenUI (`RinNguyens/senui`)
- **Components incorporated:** `src/components/sen/bronze-drum.tsx` (`BronzeDrum`), `src/components/sen/power-lines.tsx` (`PowerLines`), `src/components/sen/moon-phase.tsx` (`MoonPhase`), `src/components/sen/status-stamp.tsx` (`StatusStamp`), `src/components/sen/timeline.tsx` (`Timeline`), `src/components/sen/activity-rings.tsx` (`ActivityRings`)
- **License:** MIT License
- **Source:** https://github.com/RinNguyens/senui · https://senui.app
- **Modifications:** Removed Next.js `"use client"` directive on registry-fetched files for Vite bundling; `moon-phase.tsx`, `status-stamp.tsx`, `timeline.tsx`, and `activity-rings.tsx` copied verbatim from `senui-main/components/`; all original artwork logic, animations, and attribution comments preserved verbatim. Zero `motion` dependency used.
