// pdf.js (legacy build) needs DOMMatrix, ImageData and Path2D in Node. It evaluates
// `new DOMMatrix()` at module top level, so without them importing pdf.js throws
// "DOMMatrix is not defined". This module installs them from @napi-rs/canvas and must be
// imported BEFORE pdfjs-dist.

import { canvas } from "./canvas.js";

export { canvasBinaryPath, CANVAS_BINARIES } from "./canvas.js";

for (const name of ["DOMMatrix", "ImageData", "Path2D"]) {
  if (!globalThis[name]) {
    if (!canvas[name]) throw new Error(`@napi-rs/canvas does not provide ${name}`);
    globalThis[name] = canvas[name];
  }
}
