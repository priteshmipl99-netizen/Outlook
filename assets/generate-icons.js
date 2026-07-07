/*
 * Generates the add-in icon PNGs (16, 32, 64, 80, 128 px) with no external
 * dependencies — a blue rounded tile with a white checklist glyph.
 *
 *   node assets/generate-icons.js
 */
const zlib = require("zlib");
const fs = require("fs");
const path = require("path");

const BRAND = [15, 108, 189];   // #0f6cbd
const WHITE = [255, 255, 255];

function crc32(buf) {
  let c = ~0;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
  }
  return (~c) >>> 0;
}

function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, "ascii");
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([len, typeBuf, data, crc]);
}

function encodePng(size, pixels) {
  // pixels: RGBA Uint8Array, length size*size*4
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8;   // bit depth
  ihdr[9] = 6;   // color type RGBA
  const raw = Buffer.alloc(size * (size * 4 + 1));
  for (let y = 0; y < size; y++) {
    raw[y * (size * 4 + 1)] = 0; // filter type none
    for (let x = 0; x < size * 4; x++) {
      raw[y * (size * 4 + 1) + 1 + x] = pixels[y * size * 4 + x];
    }
  }
  const idat = zlib.deflateSync(raw);
  return Buffer.concat([
    sig,
    chunk("IHDR", ihdr),
    chunk("IDAT", idat),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

function drawIcon(size) {
  const px = new Uint8Array(size * size * 4);
  const radius = size * 0.18;

  const set = (x, y, rgb, a = 255) => {
    if (x < 0 || y < 0 || x >= size || y >= size) return;
    const i = (y * size + x) * 4;
    px[i] = rgb[0]; px[i + 1] = rgb[1]; px[i + 2] = rgb[2]; px[i + 3] = a;
  };

  // Rounded-corner brand tile.
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const inCorner =
        (x < radius && y < radius && dist(x, y, radius, radius) > radius) ||
        (x >= size - radius && y < radius && dist(x, y, size - radius, radius) > radius) ||
        (x < radius && y >= size - radius && dist(x, y, radius, size - radius) > radius) ||
        (x >= size - radius && y >= size - radius && dist(x, y, size - radius, size - radius) > radius);
      if (!inCorner) set(x, y, BRAND, 255);
    }
  }

  // Three checklist rows: a small check + a line, scaled to icon size.
  const rowH = size / 4;
  const lw = Math.max(1, Math.round(size * 0.06)); // stroke width
  for (let r = 0; r < 3; r++) {
    const cy = Math.round(rowH * (r + 1));
    // check mark (two strokes forming a tick)
    const cx = Math.round(size * 0.26);
    const s = Math.max(1, Math.round(size * 0.05));
    for (let t = 0; t < s * 2; t++) {
      thick(set, cx - s + t * 0.5, cy + t * 0.5, lw, WHITE);       // down stroke
    }
    for (let t = 0; t < s * 3; t++) {
      thick(set, cx + t * 0.6, cy + s - t * 0.6, lw, WHITE);       // up stroke
    }
    // line to the right of the check
    for (let x = Math.round(size * 0.42); x < Math.round(size * 0.82); x++) {
      thick(set, x, cy, lw, WHITE);
    }
  }
  return px;
}

function thick(set, x, y, w, rgb) {
  const half = Math.floor(w / 2);
  for (let dy = -half; dy <= half; dy++) {
    for (let dx = -half; dx <= half; dx++) {
      set(Math.round(x + dx), Math.round(y + dy), rgb, 255);
    }
  }
}

function dist(x, y, cx, cy) {
  return Math.sqrt((x - cx) ** 2 + (y - cy) ** 2);
}

const outDir = path.join(__dirname);
[16, 32, 64, 80, 128].forEach((size) => {
  const png = encodePng(size, drawIcon(size));
  fs.writeFileSync(path.join(outDir, `icon-${size}.png`), png);
  console.log(`wrote icon-${size}.png (${png.length} bytes)`);
});
