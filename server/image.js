// Image tool: decode a picture with Skia (@napi-rs/canvas), apply its EXIF orientation,
// scale it down to a readable size and return it as PNG or JPEG.

import fs from "node:fs/promises";
import path from "node:path";
import { canvas } from "./canvas.js";
import { resolveAllowedFile } from "./paths.js";

export const IMAGE_EXT = [".jpg", ".jpeg", ".jpe", ".jfif", ".png", ".gif", ".webp", ".bmp", ".avif"];
// Recognised so the error can say what to do instead of a generic "unsupported type".
const UNSUPPORTED_EXT = [".heic", ".heif", ".tif", ".tiff"];
const MAX_IMAGE_BYTES = 100 * 1024 * 1024;
const MAX_SOURCE_PIXELS = 150_000_000; // ~12k × 12k; larger images would need gigabytes to decode
export const DEFAULT_MAX_SIZE = 1600;
export const MAX_MAX_SIZE = 2200; // same cap as pdf_render_page
const PNG_SIZE_LIMIT = 3.5 * 1024 * 1024;
const JPEG_QUALITY = 85;

/** Identify the real format from the file's first bytes (extensions are often wrong). */
export function sniffFormat(buf) {
  const ascii = (a, b) => buf.subarray(a, b).toString("latin1");
  if (buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) return "JPEG";
  if (ascii(0, 8) === "\x89PNG\r\n\x1a\n") return "PNG";
  if (ascii(0, 4) === "GIF8") return "GIF";
  if (ascii(0, 4) === "RIFF" && ascii(8, 12) === "WEBP") return "WebP";
  if (ascii(0, 2) === "BM") return "BMP";
  if (ascii(4, 8) === "ftyp") {
    const brand = ascii(8, 12);
    if (brand === "avif" || brand === "avis") return "AVIF";
    if (/^(heic|heix|hevc|hevx|heim|heis|mif1|msf1)$/.test(brand)) return "HEIC";
  }
  if (ascii(0, 4) === "II*\0" || ascii(0, 4) === "MM\0*") return "TIFF";
  return null;
}

const formatSize = (n) => (n < 1024 * 1024 ? `${Math.max(1, Math.round(n / 1024))} KB` : `${(n / (1024 * 1024)).toFixed(1)} MB`);

function unsupportedMessage(format) {
  return format === "HEIC"
    ? "HEIC/HEIF images (the iPhone photo format) cannot be opened. Save or export the photo as JPEG first."
    : "TIFF images cannot be opened. Save the image as PNG or JPEG first.";
}

export async function imageRead(inputPath, { maxSize = DEFAULT_MAX_SIZE, format = "auto" } = {}) {
  const file = resolveAllowedFile(inputPath, [...IMAGE_EXT, ...UNSUPPORTED_EXT]);
  const ext = path.extname(file.realPath).toLowerCase();
  if (UNSUPPORTED_EXT.includes(ext)) throw new Error(unsupportedMessage(ext.startsWith(".hei") ? "HEIC" : "TIFF"));
  if (file.size > MAX_IMAGE_BYTES) throw new Error(`Image is too large (${formatSize(file.size)}; the limit is ${formatSize(MAX_IMAGE_BYTES)}).`);
  if (file.size === 0) throw new Error("The image file is empty.");

  const buf = await fs.readFile(file.realPath);
  const sourceFormat = sniffFormat(buf);
  if (sourceFormat === "HEIC" || sourceFormat === "TIFF") throw new Error(unsupportedMessage(sourceFormat));

  let img;
  try {
    img = await canvas.loadImage(buf);
  } catch (err) {
    throw new Error(`Could not decode the image${sourceFormat ? ` (${sourceFormat})` : ""}; the file may be damaged or not really an image: ${err?.message || err}`);
  }
  // Width/height already reflect the EXIF orientation (Skia applies it when decoding).
  const { width: srcW, height: srcH } = img;
  if (!srcW || !srcH) throw new Error("Could not decode the image: it has no pixels.");
  if (srcW * srcH > MAX_SOURCE_PIXELS) throw new Error(`Image is too large to open (${srcW}×${srcH} pixels).`);

  const limit = Math.max(16, Math.min(MAX_MAX_SIZE, Math.round(maxSize)));
  const scale = Math.min(1, limit / Math.max(srcW, srcH));
  const width = Math.max(1, Math.round(srcW * scale));
  const height = Math.max(1, Math.round(srcH * scale));

  const draw = (opaque) => {
    const cv = canvas.createCanvas(width, height);
    const ctx = cv.getContext("2d");
    if (opaque) {
      ctx.fillStyle = "#ffffff"; // JPEG has no transparency: flatten onto white, not black
      ctx.fillRect(0, 0, width, height);
    }
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = "high";
    ctx.drawImage(img, 0, 0, width, height);
    return cv;
  };
  const jpegOut = async () => ({ mimeType: "image/jpeg", bytes: await draw(true).encode("jpeg", JPEG_QUALITY) });

  // Photos stay JPEG; lossless sources (screenshots, scans saved as PNG) stay PNG unless huge.
  let out;
  if (format === "jpeg" || (format === "auto" && sourceFormat === "JPEG")) out = await jpegOut();
  else {
    out = { mimeType: "image/png", bytes: await draw(false).encode("png") };
    if (format === "auto" && out.bytes.length > PNG_SIZE_LIMIT) out = await jpegOut();
  }

  const name = path.basename(file.realPath);
  const original = `${srcW}×${srcH}px${sourceFormat ? ` ${sourceFormat}` : ""}, ${formatSize(file.size)}`;
  const shown = `${width}×${height}px ${out.mimeType}, ${formatSize(out.bytes.length)}`;
  const caption =
    scale < 1
      ? `${name} — ${original}; shown scaled down to ${shown}.` +
        (limit < MAX_MAX_SIZE ? ` For more detail, call again with a larger max_size (up to ${MAX_MAX_SIZE}).` : "")
      : `${name} — ${original}; shown at full size (${shown}).`;
  return { image: { data: Buffer.from(out.bytes).toString("base64"), mimeType: out.mimeType }, caption };
}
