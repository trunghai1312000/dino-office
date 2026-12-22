import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const outDir = path.join(rootDir, "public", "ocr");

const copies = [
  {
    src: path.join(rootDir, "node_modules", "tesseract.js", "dist", "worker.min.js"),
    dest: path.join(outDir, "worker.min.js"),
  },
  // All 3 LSTM .wasm.js variants (each embeds its WASM inline — no separate .wasm fetch needed)
  {
    src: path.join(rootDir, "node_modules", "tesseract.js-core", "tesseract-core-relaxedsimd-lstm.wasm.js"),
    dest: path.join(outDir, "core", "tesseract-core-relaxedsimd-lstm.wasm.js"),
  },
  {
    src: path.join(rootDir, "node_modules", "tesseract.js-core", "tesseract-core-simd-lstm.wasm.js"),
    dest: path.join(outDir, "core", "tesseract-core-simd-lstm.wasm.js"),
  },
  {
    src: path.join(rootDir, "node_modules", "tesseract.js-core", "tesseract-core-lstm.wasm.js"),
    dest: path.join(outDir, "core", "tesseract-core-lstm.wasm.js"),
  },
  // Offline LSTM language models (4.0.0_best_int = tessdata_best int8 quantized, compact & accurate)
  {
    src: path.join(rootDir, "node_modules", "@tesseract.js-data", "vie", "4.0.0_best_int", "vie.traineddata.gz"),
    dest: path.join(outDir, "lang", "vie.traineddata.gz"),
  },
  {
    src: path.join(rootDir, "node_modules", "@tesseract.js-data", "eng", "4.0.0_best_int", "eng.traineddata.gz"),
    dest: path.join(outDir, "lang", "eng.traineddata.gz"),
  },
  // ONNX Runtime Web WASM runtime for offline PaddleOCR v5 Det + VieSVTR Vietnamese Rec
  {
    src: path.join(rootDir, "node_modules", "onnxruntime-web", "dist", "ort-wasm-simd-threaded.wasm"),
    dest: path.join(outDir, "ort", "ort-wasm-simd-threaded.wasm"),
  },
  {
    src: path.join(rootDir, "node_modules", "onnxruntime-web", "dist", "ort-wasm-simd-threaded.mjs"),
    dest: path.join(outDir, "ort", "ort-wasm-simd-threaded.mjs"),
  },
];

let totalBytes = 0;
for (const { src, dest } of copies) {
  if (!fs.existsSync(src)) {
    throw new Error(`Missing OCR asset source: ${src}`);
  }
  fs.mkdirSync(path.dirname(dest), { recursive: true });
  fs.copyFileSync(src, dest);
  const size = fs.statSync(dest).size;
  totalBytes += size;
  console.log(`Copied ${path.relative(rootDir, dest)} (${(size / (1024 * 1024)).toFixed(2)} MB)`);
}
console.log(`Total offline OCR assets: ${(totalBytes / (1024 * 1024)).toFixed(2)} MB`);
