import type { PdfPageLine, PdfTextSpan } from "@/modules/pdf/features/pdfConvertEngine";

/**
 * 100% offline Vietnamese OCR engine powered by:
 * - Detector: PaddlePaddle/PP-OCRv5_mobile_det_onnx (4.60 MB, Apache-2.0, DBNet BGR)
 * - Recognizer: ngocthua830/viesvtr viesvtr_v7.onnx (29.26 MB, CC-BY-NC-4.0, 229-char VietOCR CTC RGB)
 * - Runtime: onnxruntime-web single-threaded WASM SIMD (0 SharedArrayBuffer, 0 CDN)
 */

export interface DetectedBox {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
  score: number;
}

export interface CtcDecodeResult {
  text: string;
  confidence: number;
}

export interface PaddleOcrSession {
  recognizeCanvas: (
    canvas: HTMLCanvasElement,
    pageWidthPt: number,
    pageHeightPt: number
  ) => Promise<PdfPageLine[]>;
  terminate: () => Promise<void>;
}

const DET_LONG_SIDE = 1280;
const DET_MEAN = [0.485, 0.456, 0.406] as const;
const DET_STD = [0.229, 0.224, 0.225] as const;

const REC_HEIGHT = 64;
const REC_W_STRIDE = 4;
const REC_W_MIN = 32;
const REC_W_MAX = 1600;

/**
 * Pure DBNet probability map post-processor:
 * thresholds the probability map, finds 4-connected components via iterative BFS,
 * filters tiny/low-score regions, unclips bounding boxes, and scales back to source px.
 */
export function extractBoxesFromProbMap(
  probMap: Float32Array,
  mapWidth: number,
  mapHeight: number,
  opts: {
    thresh?: number;
    boxThresh?: number;
    minArea?: number;
    unclipRatio?: number;
    scaleX?: number;
    scaleY?: number;
    maxWidth?: number;
    maxHeight?: number;
    maxCandidates?: number;
  } = {}
): DetectedBox[] {
  const thresh = opts.thresh ?? 0.3;
  const boxThresh = opts.boxThresh ?? 0.5;
  const minArea = opts.minArea ?? 12;
  const unclipRatio = opts.unclipRatio ?? 1.5;
  const scaleX = opts.scaleX ?? 1;
  const scaleY = opts.scaleY ?? 1;
  const maxWidth = opts.maxWidth ?? mapWidth * scaleX;
  const maxHeight = opts.maxHeight ?? mapHeight * scaleY;
  const maxCandidates = opts.maxCandidates ?? 800;

  const total = mapWidth * mapHeight;
  if (total === 0 || probMap.length < total) return [];

  const visited = new Uint8Array(total);
  const queue = new Int32Array(total);
  const boxes: DetectedBox[] = [];

  for (let startIdx = 0; startIdx < total; startIdx++) {
    if (visited[startIdx] || probMap[startIdx]! < thresh) continue;

    let head = 0;
    let tail = 0;
    queue[tail++] = startIdx;
    visited[startIdx] = 1;

    let minX = mapWidth;
    let minY = mapHeight;
    let maxX = 0;
    let maxY = 0;
    let area = 0;
    let scoreSum = 0;

    while (head < tail) {
      const idx = queue[head++]!;
      const y = Math.floor(idx / mapWidth);
      const x = idx - y * mapWidth;

      area += 1;
      scoreSum += probMap[idx]!;
      if (x < minX) minX = x;
      if (x > maxX) maxX = x;
      if (y < minY) minY = y;
      if (y > maxY) maxY = y;

      if (x > 0 && !visited[idx - 1] && probMap[idx - 1]! >= thresh) {
        visited[idx - 1] = 1;
        queue[tail++] = idx - 1;
      }
      if (x + 1 < mapWidth && !visited[idx + 1] && probMap[idx + 1]! >= thresh) {
        visited[idx + 1] = 1;
        queue[tail++] = idx + 1;
      }
      if (y > 0 && !visited[idx - mapWidth] && probMap[idx - mapWidth]! >= thresh) {
        visited[idx - mapWidth] = 1;
        queue[tail++] = idx - mapWidth;
      }
      if (
        y + 1 < mapHeight &&
        !visited[idx + mapWidth] &&
        probMap[idx + mapWidth]! >= thresh
      ) {
        visited[idx + mapWidth] = 1;
        queue[tail++] = idx + mapWidth;
      }
    }

    if (area < minArea) continue;
    const meanScore = scoreSum / area;
    if (meanScore < boxThresh) continue;

    const bw = maxX - minX + 1;
    const bh = maxY - minY + 1;
    if (bw < 3 || bh < 3) continue;

    // DBNet unclip expansion proportional to box area / perimeter
    const perimeter = 2 * (bw + bh);
    const pad = Math.max(1.5, ((bw * bh) * unclipRatio) / Math.max(1, perimeter));
    const padX = Math.max(pad, bh * 0.2);
    const padY = Math.max(pad * 0.72, bh * 0.16);

    const x0 = Math.max(0, (minX - padX) * scaleX);
    const y0 = Math.max(0, (minY - padY) * scaleY);
    const x1 = Math.min(maxWidth, (maxX + 1 + padX) * scaleX);
    const y1 = Math.min(maxHeight, (maxY + 1 + padY) * scaleY);

    if (x1 - x0 < 6 || y1 - y0 < 6) continue;
    boxes.push({ x0, y0, x1, y1, score: meanScore });
    if (boxes.length >= maxCandidates) break;
  }

  return sortBoxesReadingOrder(boxes);
}

/** Groups detected boxes into top-to-bottom visual rows, sorted left-to-right. */
export function sortBoxesReadingOrder(boxes: DetectedBox[]): DetectedBox[] {
  if (boxes.length <= 1) return [...boxes];
  const sorted = [...boxes].sort((a, b) => {
    const cyA = (a.y0 + a.y1) / 2;
    const cyB = (b.y0 + b.y1) / 2;
    const h = Math.min(a.y1 - a.y0, b.y1 - b.y0);
    if (Math.abs(cyA - cyB) <= Math.max(4, h * 0.55)) {
      return a.x0 - b.x0;
    }
    return cyA - cyB;
  });
  return sorted;
}

/**
 * Pure greedy CTC decoder matching VieSVTR / VietOCR vocab convention:
 * index 0 is CTC blank; indices 1..N map to `dictChars[idx - 1]`.
 */
export function ctcGreedyDecode(
  logits: Float32Array,
  timeSteps: number,
  numClasses: number,
  dictChars: string[]
): CtcDecodeResult {
  if (timeSteps <= 0 || numClasses <= 1) {
    return { text: "", confidence: 0 };
  }

  let prev = -1;
  let out = "";
  let confSum = 0;
  let confCount = 0;

  for (let t = 0; t < timeSteps; t++) {
    const offset = t * numClasses;
    let bestIdx = 0;
    let bestLogit = -Infinity;
    for (let c = 0; c < numClasses; c++) {
      const v = logits[offset + c]!;
      if (v > bestLogit) {
        bestLogit = v;
        bestIdx = c;
      }
    }

    if (bestIdx !== 0 && bestIdx !== prev) {
      const ch = dictChars[bestIdx - 1];
      if (ch !== undefined) {
        out += ch;
        // Softmax confidence of the winning non-blank class
        let expSum = 0;
        for (let c = 0; c < numClasses; c++) {
          expSum += Math.exp(logits[offset + c]! - bestLogit);
        }
        confSum += expSum > 0 ? 1 / expSum : 0;
        confCount += 1;
      }
    }
    prev = bestIdx;
  }

  return {
    text: out.replace(/\s+/g, " ").trim(),
    confidence: confCount > 0 ? confSum / confCount : 0,
  };
}

/**
 * Replaces saturated red stamp ink pixels (Vietnamese official seals/signatures)
 * with pure white so DBNet and VieSVTR do not emit garbled fragments like "NH 8"
 * or merge seal ink into the signer's name.
 */
export function suppressRedStampOnImageData(rgba: Uint8ClampedArray): void {
  for (let i = 0; i < rgba.length; i += 4) {
    const r = rgba[i]!;
    const g = rgba[i + 1]!;
    const b = rgba[i + 2]!;
    if (r > 130 && r - g > 38 && r - b > 38) {
      rgba[i] = 255;
      rgba[i + 1] = 255;
      rgba[i + 2] = 255;
    }
  }
}

function buildCleanCanvas(sourceCanvas: HTMLCanvasElement): HTMLCanvasElement {
  const clean = document.createElement("canvas");
  clean.width = sourceCanvas.width;
  clean.height = sourceCanvas.height;
  const ctx = clean.getContext("2d")!;
  ctx.fillStyle = "#FFFFFF";
  ctx.fillRect(0, 0, clean.width, clean.height);
  ctx.drawImage(sourceCanvas, 0, 0);
  const imgData = ctx.getImageData(0, 0, clean.width, clean.height);
  suppressRedStampOnImageData(imgData.data);
  ctx.putImageData(imgData, 0, 0);
  return clean;
}

function buildDetInput(
  sourceCanvas: HTMLCanvasElement
): { data: Float32Array; width: number; height: number; scaleX: number; scaleY: number } {
  const srcW = sourceCanvas.width;
  const srcH = sourceCanvas.height;
  const ratio = Math.min(1, DET_LONG_SIDE / Math.max(srcW, srcH, 1));
  const width = Math.max(32, Math.round((srcW * ratio) / 32) * 32);
  const height = Math.max(32, Math.round((srcH * ratio) / 32) * 32);

  const tmp = document.createElement("canvas");
  tmp.width = width;
  tmp.height = height;
  const ctx = tmp.getContext("2d")!;
  ctx.fillStyle = "#FFFFFF";
  ctx.fillRect(0, 0, width, height);
  ctx.drawImage(sourceCanvas, 0, 0, width, height);

  const rgba = ctx.getImageData(0, 0, width, height).data;
  const planeSize = width * height;
  const data = new Float32Array(3 * planeSize);

  // PaddleOCR PP-OCRv5_mobile_det expects BGR order with ImageNet normalization
  for (let i = 0; i < planeSize; i++) {
    const p = i * 4;
    const r = rgba[p]! / 255;
    const g = rgba[p + 1]! / 255;
    const b = rgba[p + 2]! / 255;
    data[i] = (b - DET_MEAN[0]) / DET_STD[0];
    data[planeSize + i] = (g - DET_MEAN[1]) / DET_STD[1];
    data[2 * planeSize + i] = (r - DET_MEAN[2]) / DET_STD[2];
  }

  return {
    data,
    width,
    height,
    scaleX: srcW / width,
    scaleY: srcH / height,
  };
}

function buildRecInput(
  sourceCanvas: HTMLCanvasElement,
  box: DetectedBox
): { data: Float32Array; width: number; height: number } {
  const sx = Math.max(0, Math.floor(box.x0));
  const sy = Math.max(0, Math.floor(box.y0));
  const sw = Math.max(1, Math.min(sourceCanvas.width - sx, Math.ceil(box.x1 - sx)));
  const sh = Math.max(1, Math.min(sourceCanvas.height - sy, Math.ceil(box.y1 - sy)));

  const rawW = Math.ceil((REC_HEIGHT * sw) / sh);
  const alignedW = Math.ceil(rawW / REC_W_STRIDE) * REC_W_STRIDE;
  const targetW = Math.max(REC_W_MIN, Math.min(REC_W_MAX, alignedW));

  const tmp = document.createElement("canvas");
  tmp.width = targetW;
  tmp.height = REC_HEIGHT;
  const ctx = tmp.getContext("2d")!;
  ctx.fillStyle = "#FFFFFF";
  ctx.fillRect(0, 0, targetW, REC_HEIGHT);
  ctx.drawImage(sourceCanvas, sx, sy, sw, sh, 0, 0, targetW, REC_HEIGHT);

  const rgba = ctx.getImageData(0, 0, targetW, REC_HEIGHT).data;
  const planeSize = targetW * REC_HEIGHT;
  const data = new Float32Array(3 * planeSize);

  // VieSVTR expects RGB order normalized to [-1, 1]
  for (let i = 0; i < planeSize; i++) {
    const p = i * 4;
    data[i] = (rgba[p]! / 255 - 0.5) / 0.5;
    data[planeSize + i] = (rgba[p + 1]! / 255 - 0.5) / 0.5;
    data[2 * planeSize + i] = (rgba[p + 2]! / 255 - 0.5) / 0.5;
  }

  return { data, width: targetW, height: REC_HEIGHT };
}

function mergeSpansIntoPdfLines(
  items: Array<{ box: DetectedBox; text: string }>,
  canvasW: number,
  canvasH: number,
  pageWidthPt: number,
  pageHeightPt: number
): PdfPageLine[] {
  if (items.length === 0 || canvasW <= 0 || canvasH <= 0) return [];
  const sx = pageWidthPt / canvasW;
  const sy = pageHeightPt / canvasH;

  const spans: PdfTextSpan[] = items.map((it) => ({
    str: it.text,
    x: Math.max(0, it.box.x0 * sx),
    y: Math.max(0, pageHeightPt - it.box.y1 * sy),
    width: Math.max(4, (it.box.x1 - it.box.x0) * sx),
    height: Math.max(6, (it.box.y1 - it.box.y0) * sy),
  }));

  spans.sort((a, b) => b.y - a.y || a.x - b.x);

  const lines: PdfPageLine[] = [];
  for (const sp of spans) {
    const last = lines[lines.length - 1];
    const tol = last ? Math.max(4, last.fontSize * 0.55) : 5;
    if (last && Math.abs(last.y - sp.y) <= tol) {
      last.spans.push(sp);
      last.fontSize = Math.max(last.fontSize, sp.height * 0.78);
    } else {
      lines.push({
        y: sp.y,
        fontSize: Math.max(7, Math.min(36, sp.height * 0.78)),
        spans: [sp],
        text: "",
      });
    }
  }

  for (const line of lines) {
    line.spans.sort((a, b) => a.x - b.x);
    line.text = line.spans
      .map((s) => s.str.trim())
      .filter(Boolean)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim();
  }

  return lines.filter((l) => l.text.length > 0);
}

export async function isPaddleOcrAvailable(): Promise<boolean> {
  if (typeof window === "undefined" || typeof fetch === "undefined") {
    return false;
  }
  try {
    const baseHref = window.location.href;
    const res = await fetch(new URL("/ocr/paddle/dict_vi.txt", baseHref).href, {
      method: "HEAD",
    });
    return res.ok;
  } catch {
    return false;
  }
}

export async function createPaddleOcrSession(
  onProgress?: (pct: number, statusVi: string) => void
): Promise<PaddleOcrSession> {
  onProgress?.(5, "Đang nạp lõi ONNX Runtime offline...");
  const ort = await import("onnxruntime-web/wasm");

  const baseHref = window.location.href;
  ort.env.wasm.wasmPaths = new URL("/ocr/ort/", baseHref).href;
  // Single-threaded WASM SIMD avoids SharedArrayBuffer requirements in Tauri WebView2
  ort.env.wasm.numThreads = 1;
  ort.env.wasm.simd = true;
  ort.env.wasm.proxy = false;

  onProgress?.(18, "Đang tải mô hình phát hiện vùng chữ (PP-OCRv5)...");
  const [detRes, recRes, dictRes] = await Promise.all([
    fetch(new URL("/ocr/paddle/det.onnx", baseHref).href),
    fetch(new URL("/ocr/paddle/rec_vi.onnx", baseHref).href),
    fetch(new URL("/ocr/paddle/dict_vi.txt", baseHref).href),
  ]);

  if (!detRes.ok || !recRes.ok || !dictRes.ok) {
    throw new Error("Thiếu tệp mô hình PaddleOCR/VieSVTR offline trong /ocr/paddle/.");
  }

  const [detBuf, recBuf, dictText] = await Promise.all([
    detRes.arrayBuffer(),
    recRes.arrayBuffer(),
    dictRes.text(),
  ]);
  const dictChars = Array.from(dictText);

  onProgress?.(45, "Đang khởi tạo mô hình nhận diện tiếng Việt (VieSVTR)...");
  const detSession = await ort.InferenceSession.create(detBuf, {
    executionProviders: ["wasm"],
  });
  const recSession = await ort.InferenceSession.create(recBuf, {
    executionProviders: ["wasm"],
  });

  const detInputName = detSession.inputNames[0]!;
  const detOutputName = detSession.outputNames[0]!;
  const recInputName = recSession.inputNames[0]!;
  const recOutputName = recSession.outputNames[0]!;

  onProgress?.(60, "Đã sẵn sàng OCR tiếng Việt ONNX.");

  return {
    async recognizeCanvas(canvas, pageWidthPt, pageHeightPt) {
      onProgress?.(10, "Đang lọc dấu đỏ & phát hiện dòng chữ...");
      const cleanCanvas = buildCleanCanvas(canvas);
      const detPrep = buildDetInput(cleanCanvas);
      const detTensor = new ort.Tensor("float32", detPrep.data, [
        1,
        3,
        detPrep.height,
        detPrep.width,
      ]);
      const detOut = await detSession.run({ [detInputName]: detTensor });
      const probTensor = detOut[detOutputName]!;
      const probData = probTensor.data as Float32Array;
      const outH = Number(probTensor.dims[2] ?? detPrep.height);
      const outW = Number(probTensor.dims[3] ?? detPrep.width);

      const boxes = extractBoxesFromProbMap(probData, outW, outH, {
        thresh: 0.3,
        boxThresh: 0.5,
        unclipRatio: 1.5,
        scaleX: cleanCanvas.width / outW,
        scaleY: cleanCanvas.height / outH,
        maxWidth: cleanCanvas.width,
        maxHeight: cleanCanvas.height,
      });

      const recognized: Array<{ box: DetectedBox; text: string }> = [];
      for (let i = 0; i < boxes.length; i++) {
        const box = boxes[i]!;
        const recPrep = buildRecInput(cleanCanvas, box);
        const recTensor = new ort.Tensor("float32", recPrep.data, [
          1,
          3,
          recPrep.height,
          recPrep.width,
        ]);
        const recOut = await recSession.run({ [recInputName]: recTensor });
        const logitsTensor = recOut[recOutputName]!;
        const timeSteps = Number(logitsTensor.dims[1] ?? 0);
        const numClasses = Number(logitsTensor.dims[2] ?? 0);
        const decoded = ctcGreedyDecode(
          logitsTensor.data as Float32Array,
          timeSteps,
          numClasses,
          dictChars
        );

        if (decoded.text && decoded.confidence >= 0.25) {
          recognized.push({ box, text: decoded.text });
        }

        if (i % 6 === 0 || i === boxes.length - 1) {
          const pct = 20 + Math.round(((i + 1) / Math.max(1, boxes.length)) * 75);
          onProgress?.(pct, `Đang đọc dòng ${i + 1}/${boxes.length}...`);
        }
      }

      return mergeSpansIntoPdfLines(
        recognized,
        canvas.width,
        canvas.height,
        pageWidthPt,
        pageHeightPt
      );
    },

    async terminate() {
      await Promise.allSettled([detSession.release(), recSession.release()]);
    },
  };
}
