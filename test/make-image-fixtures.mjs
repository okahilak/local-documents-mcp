// Image fixtures for image_read: real photos/scans in several formats, plus edge cases
// (EXIF rotation, transparency, wrong extension, HEIC, damaged files, an escape target).
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createCanvas } from "@napi-rs/canvas";

const here = path.dirname(fileURLToPath(import.meta.url));
const allowed = path.join(here, "fixtures", "allowed");
const outside = path.join(here, "fixtures", "outside");
const imgDir = path.join(allowed, "images");
fs.mkdirSync(imgDir, { recursive: true });

/** Left half red, right half white (or transparent). */
function halves(w, h, { transparentRight = false } = {}) {
  const cv = createCanvas(w, h);
  const g = cv.getContext("2d");
  if (!transparentRight) {
    g.fillStyle = "#ffffff";
    g.fillRect(0, 0, w, h);
  }
  g.fillStyle = "#ff0000";
  g.fillRect(0, 0, w / 2, h);
  return cv;
}

/** Insert an EXIF APP1 segment with the given orientation right after the JPEG SOI marker. */
export function withExifOrientation(jpeg, orientation) {
  const tiff = Buffer.from([0x4d, 0x4d, 0, 0x2a, 0, 0, 0, 8, 0, 1, 0x01, 0x12, 0, 3, 0, 0, 0, 1, 0, orientation, 0, 0, 0, 0, 0, 0]);
  const body = Buffer.concat([Buffer.from("Exif\0\0", "latin1"), tiff]);
  const len = body.length + 2;
  return Buffer.concat([jpeg.subarray(0, 2), Buffer.from([0xff, 0xe1, len >> 8, len & 255]), body, jpeg.subarray(2)]);
}

// A "phone photo": 3000×2000 JPEG, larger than the default max_size.
fs.writeFileSync(path.join(imgDir, "photo.jpg"), await halves(3000, 2000).encode("jpeg", 90));
// Small JPEG taken with the phone turned (EXIF orientation 6 = rotate 90° clockwise), saved as .jfif.
fs.writeFileSync(path.join(imgDir, "PASSPORT.jfif"), withExifOrientation(await halves(400, 200).encode("jpeg", 90), 6));
// Lossless sources.
fs.writeFileSync(path.join(imgDir, "transparent.png"), await halves(300, 100, { transparentRight: true }).encode("png"));
fs.writeFileSync(path.join(imgDir, "scan.webp"), await halves(300, 100).encode("webp", 95));
fs.writeFileSync(path.join(imgDir, "pixel.gif"), Buffer.from("R0lGODlhAQABAIAAAP8AAP///yH5BAAAAAAALAAAAAABAAEAAAICRAEAOw==", "base64")); // 1×1 red
{
  // 2×1 24-bit BMP: left red, right white.
  const bmp = Buffer.alloc(62);
  bmp.write("BM");
  bmp.writeUInt32LE(62, 2);
  bmp.writeUInt32LE(54, 10);
  bmp.writeUInt32LE(40, 14);
  bmp.writeInt32LE(2, 18);
  bmp.writeInt32LE(1, 22);
  bmp.writeUInt16LE(1, 26);
  bmp.writeUInt16LE(24, 28);
  bmp.writeUInt32LE(8, 34);
  bmp.set([0, 0, 255, 255, 255, 255], 54);
  fs.writeFileSync(path.join(imgDir, "tiny.bmp"), bmp);
}
// A PNG saved with a .jpg name: the content decides the format.
fs.writeFileSync(path.join(imgDir, "really-a-png.jpg"), await halves(200, 100).encode("png"));
// HEIC: only the header matters (it must be refused), once with its own extension and once renamed.
const heic = Buffer.concat([Buffer.from([0, 0, 0, 0x18]), Buffer.from("ftypheic\0\0\0\0mif1heic", "latin1"), Buffer.alloc(64)]);
fs.writeFileSync(path.join(imgDir, "IMG_0001.HEIC"), heic);
fs.writeFileSync(path.join(imgDir, "renamed-heic.jpg"), heic);
// Damaged and empty files.
fs.writeFileSync(path.join(imgDir, "broken.png"), Buffer.from("\x89PNG\r\n\x1a\nthis is not really a png", "latin1"));
fs.writeFileSync(path.join(imgDir, "empty.jpg"), Buffer.alloc(0));
// Escape target outside the allowed directory.
fs.writeFileSync(path.join(outside, "secret.png"), await halves(10, 10).encode("png"));
try {
  fs.symlinkSync(path.join(outside, "secret.png"), path.join(imgDir, "link-to-secret.png"));
} catch (e) {
  console.error("image symlink creation skipped:", e.code);
}
