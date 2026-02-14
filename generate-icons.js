#!/usr/bin/env node

/**
 * Generates minimal PNG icon files for the Outlook add-in.
 * These are simple blue "forward arrow" icons at required sizes.
 *
 * Run: node generate-icons.js
 *
 * For production, replace assets/*.png with properly designed icons.
 */

const fs = require("fs");
const path = require("path");

// Minimal PNG generator - creates a simple colored square with an arrow shape
// PNG format: signature + IHDR + IDAT (uncompressed) + IEND

function createPng(width, height, drawFunc) {
  const pixels = [];
  for (let y = 0; y < height; y++) {
    pixels.push(0); // filter byte: None
    for (let x = 0; x < width; x++) {
      const color = drawFunc(x, y, width, height);
      pixels.push(color.r, color.g, color.b, color.a);
    }
  }

  const rawData = Buffer.from(pixels);

  // Deflate the raw data using zlib
  const zlib = require("zlib");
  const compressed = zlib.deflateSync(rawData);

  // Build PNG file
  const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);

  // IHDR chunk
  const ihdrData = Buffer.alloc(13);
  ihdrData.writeUInt32BE(width, 0);
  ihdrData.writeUInt32BE(height, 4);
  ihdrData[8] = 8;  // bit depth
  ihdrData[9] = 6;  // color type: RGBA
  ihdrData[10] = 0; // compression
  ihdrData[11] = 0; // filter
  ihdrData[12] = 0; // interlace
  const ihdr = makeChunk("IHDR", ihdrData);

  // IDAT chunk
  const idat = makeChunk("IDAT", compressed);

  // IEND chunk
  const iend = makeChunk("IEND", Buffer.alloc(0));

  return Buffer.concat([signature, ihdr, idat, iend]);
}

function makeChunk(type, data) {
  const length = Buffer.alloc(4);
  length.writeUInt32BE(data.length, 0);

  const typeBuffer = Buffer.from(type, "ascii");
  const crcInput = Buffer.concat([typeBuffer, data]);
  const crc = crc32(crcInput);

  const crcBuffer = Buffer.alloc(4);
  crcBuffer.writeUInt32BE(crc, 0);

  return Buffer.concat([length, typeBuffer, data, crcBuffer]);
}

// CRC-32 implementation for PNG chunks
function crc32(buf) {
  let table = crc32.table;
  if (!table) {
    table = crc32.table = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let j = 0; j < 8; j++) {
        c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      }
      table[i] = c;
    }
  }
  let crc = 0xFFFFFFFF;
  for (let i = 0; i < buf.length; i++) {
    crc = table[(crc ^ buf[i]) & 0xFF] ^ (crc >>> 8);
  }
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

// Draw a forward-arrow icon on a blue background
function drawForwardIcon(x, y, w, h) {
  const bg = { r: 0, g: 120, b: 212, a: 255 };    // Outlook blue
  const fg = { r: 255, g: 255, b: 255, a: 255 };   // White
  const transparent = { r: 0, g: 0, b: 0, a: 0 };

  // Margin for rounded-look (skip corners for a softer shape)
  const margin = Math.max(1, Math.floor(w * 0.05));
  const cornerSize = Math.max(1, Math.floor(w * 0.12));

  // Check if in corner area (rounded corners)
  const inCorner =
    (x < cornerSize && y < cornerSize && (x + y) < cornerSize) ||
    (x >= w - cornerSize && y < cornerSize && ((w - 1 - x) + y) < cornerSize) ||
    (x < cornerSize && y >= h - cornerSize && (x + (h - 1 - y)) < cornerSize) ||
    (x >= w - cornerSize && y >= h - cornerSize && ((w - 1 - x) + (h - 1 - y)) < cornerSize);

  if (inCorner) return transparent;

  // Normalize coordinates to 0-1
  const nx = x / w;
  const ny = y / h;

  // Draw a right-pointing arrow (envelope + arrow shape)
  const cx = 0.5;
  const cy = 0.5;

  // Arrow shaft
  const shaftTop = 0.38;
  const shaftBottom = 0.62;
  const shaftLeft = 0.18;
  const shaftRight = 0.55;

  // Arrow head (triangle pointing right)
  const headLeft = 0.45;
  const headRight = 0.82;
  const headTop = 0.22;
  const headBottom = 0.78;

  const inShaft = nx >= shaftLeft && nx <= shaftRight && ny >= shaftTop && ny <= shaftBottom;

  // Triangle: for x from headLeft to headRight, y narrows toward the point
  const headProgress = (nx - headLeft) / (headRight - headLeft);
  const headHalfHeight = ((headBottom - headTop) / 2) * (1 - headProgress);
  const inHead = nx >= headLeft && nx <= headRight &&
    ny >= (cy - headHalfHeight) && ny <= (cy + headHalfHeight);

  if (inShaft || inHead) return fg;
  return bg;
}

// Generate icons at required sizes
const sizes = [16, 32, 64, 80];
const outDir = path.join(__dirname, "assets");

if (!fs.existsSync(outDir)) {
  fs.mkdirSync(outDir, { recursive: true });
}

for (const size of sizes) {
  const png = createPng(size, size, drawForwardIcon);
  const filePath = path.join(outDir, `icon-${size}.png`);
  fs.writeFileSync(filePath, png);
  console.log(`Created ${filePath} (${png.length} bytes)`);
}

console.log("Icon generation complete.");
