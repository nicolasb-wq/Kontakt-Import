import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const buildDir = path.resolve(__dirname, '../build');
fs.mkdirSync(buildDir, { recursive: true });

// CRC32 table for PNG generation
const crcTable = new Uint32Array(256);
for (let n = 0; n < 256; n++) {
  let c = n;
  for (let k = 0; k < 8; k++) {
    c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  crcTable[n] = c >>> 0;
}

function crc32(buf) {
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    crc = crcTable[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function makePngChunk(type, data) {
  const typeBuf = Buffer.from(type, 'ascii');
  const lenBuf = Buffer.alloc(4);
  lenBuf.writeUInt32BE(data.length, 0);
  const crcInput = Buffer.concat([typeBuf, data]);
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(crcInput), 0);
  return Buffer.concat([lenBuf, typeBuf, data, crcBuf]);
}

function encodePngRgba(width, height, rgbaBuffer) {
  const raw = Buffer.alloc((width * 4 + 1) * height);
  for (let y = 0; y < height; y++) {
    const rowStart = y * (width * 4 + 1);
    raw[rowStart] = 0; // filter type 0
    rgbaBuffer.copy(raw, rowStart + 1, y * width * 4, (y + 1) * width * 4);
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const compressed = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    makePngChunk('IHDR', ihdr),
    makePngChunk('IDAT', compressed),
    makePngChunk('IEND', Buffer.alloc(0)),
  ]);
}

function blendPixel(buf, width, x, y, r, g, b, a = 255) {
  if (x < 0 || y < 0 || x >= width || y >= width) return;
  const idx = (y * width + x) * 4;
  const alpha = a / 255;
  const inv = 1 - alpha;
  buf[idx] = Math.round(r * alpha + buf[idx] * inv);
  buf[idx + 1] = Math.round(g * alpha + buf[idx + 1] * inv);
  buf[idx + 2] = Math.round(b * alpha + buf[idx + 2] * inv);
  buf[idx + 3] = Math.min(255, Math.round(a + buf[idx + 3] * inv));
}

function drawRoundedFluentIcon(size) {
  const buf = Buffer.alloc(size * size * 4, 0);
  const pad = Math.round(size * 0.06);
  const radius = Math.round(size * 0.22);
  const minX = pad;
  const maxX = size - pad - 1;
  const minY = pad;
  const maxY = size - pad - 1;

  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      if (x < minX || x > maxX || y < minY || y > maxY) continue;

      let inside = true;
      let cx = x;
      let cy = y;
      if (x < minX + radius && y < minY + radius) {
        cx = minX + radius;
        cy = minY + radius;
      } else if (x > maxX - radius && y < minY + radius) {
        cx = maxX - radius;
        cy = minY + radius;
      } else if (x < minX + radius && y > maxY - radius) {
        cx = minX + radius;
        cy = maxY - radius;
      } else if (x > maxX - radius && y > maxY - radius) {
        cx = maxX - radius;
        cy = maxY - radius;
      }

      if (cx !== x || cy !== y) {
        const dist = Math.hypot(x - cx, y - cy);
        if (dist > radius) inside = false;
      }

      if (inside) {
        // Fluent blue gradient (#0078d4 -> #005a9e)
        const t = (x + y) / (2 * size);
        const r = Math.round(0 + t * 8);
        const g = Math.round(134 - t * 38);
        const b = Math.round(224 - t * 58);
        const idx = (y * size + x) * 4;
        buf[idx] = r;
        buf[idx + 1] = g;
        buf[idx + 2] = b;
        buf[idx + 3] = 255;
      }
    }
  }

  // Draw crisp white contact-book silhouette in center
  const bx1 = Math.round(size * 0.28);
  const bx2 = Math.round(size * 0.74);
  const by1 = Math.round(size * 0.24);
  const by2 = Math.round(size * 0.76);
  const spineW = Math.max(2, Math.round(size * 0.06));

  for (let y = by1; y <= by2; y++) {
    for (let x = bx1; x <= bx2; x++) {
      const border = Math.max(2, Math.round(size * 0.03));
      const isEdge = x < bx1 + border || x > bx2 - border || y < by1 + border || y > by2 - border;
      if (isEdge) {
        blendPixel(buf, size, x, y, 255, 255, 255, 255);
      } else {
        blendPixel(buf, size, x, y, 255, 255, 255, 38);
      }
    }
  }

  // Book binding tabs on left
  for (let i = 0; i < 3; i++) {
    const ty = Math.round(by1 + (by2 - by1) * (0.22 + i * 0.26));
    const th = Math.max(2, Math.round(size * 0.045));
    for (let y = ty - th; y <= ty + th; y++) {
      for (let x = bx1 - spineW; x <= bx1 + Math.round(spineW * 0.6); x++) {
        blendPixel(buf, size, x, y, 255, 255, 255, 255);
      }
    }
  }

  // Head circle + shoulders inside contact book
  const headX = Math.round(size * 0.52);
  const headY = Math.round(size * 0.43);
  const headR = Math.round(size * 0.085);
  for (let y = headY - headR; y <= headY + headR; y++) {
    for (let x = headX - headR; x <= headX + headR; x++) {
      if (Math.hypot(x - headX, y - headY) <= headR) {
        blendPixel(buf, size, x, y, 255, 255, 255, 255);
      }
    }
  }

  const shY = Math.round(size * 0.65);
  const shRx = Math.round(size * 0.14);
  const shRy = Math.round(size * 0.11);
  for (let y = shY - shRy; y <= shY; y++) {
    for (let x = headX - shRx; x <= headX + shRx; x++) {
      const norm = ((x - headX) / shRx) ** 2 + ((y - shY) / shRy) ** 2;
      if (norm <= 1) {
        blendPixel(buf, size, x, y, 255, 255, 255, 255);
      }
    }
  }

  return encodePngRgba(size, size, buf);
}

function createIcoFromPngs(pngEntries) {
  const header = Buffer.alloc(6);
  header.writeUInt16LE(0, 0); // reserved
  header.writeUInt16LE(1, 2); // type 1 = ICO
  header.writeUInt16LE(pngEntries.length, 4);

  const dirEntries = [];
  let offset = 6 + pngEntries.length * 16;

  for (const { size, png } of pngEntries) {
    const entry = Buffer.alloc(16);
    entry[0] = size >= 256 ? 0 : size;
    entry[1] = size >= 256 ? 0 : size;
    entry[2] = 0; // palette
    entry[3] = 0; // reserved
    entry.writeUInt16LE(1, 4); // planes
    entry.writeUInt16LE(32, 6); // bpp
    entry.writeUInt32LE(png.length, 8);
    entry.writeUInt32LE(offset, 12);
    dirEntries.push(entry);
    offset += png.length;
  }

  return Buffer.concat([header, ...dirEntries, ...pngEntries.map((e) => e.png)]);
}

function encodeBmp24(width, height, rgbFn) {
  const rowStride = Math.ceil((width * 3) / 4) * 4;
  const pixelSize = rowStride * height;
  const fileSize = 54 + pixelSize;
  const buf = Buffer.alloc(fileSize, 0);

  // BITMAPFILEHEADER
  buf.write('BM', 0, 'ascii');
  buf.writeUInt32LE(fileSize, 2);
  buf.writeUInt32LE(54, 10);

  // BITMAPINFOHEADER
  buf.writeUInt32LE(40, 14);
  buf.writeInt32LE(width, 18);
  buf.writeInt32LE(height, 22);
  buf.writeUInt16LE(1, 26); // planes
  buf.writeUInt16LE(24, 28); // 24-bit BGR
  buf.writeUInt32LE(pixelSize, 34);

  for (let y = 0; y < height; y++) {
    // BMP stores bottom-up rows
    const bmpRow = height - 1 - y;
    const rowOffset = 54 + bmpRow * rowStride;
    for (let x = 0; x < width; x++) {
      const [r, g, b] = rgbFn(x, y, width, height);
      const px = rowOffset + x * 3;
      buf[px] = b;
      buf[px + 1] = g;
      buf[px + 2] = r;
    }
  }
  return buf;
}

const png512 = drawRoundedFluentIcon(512);
const png256 = drawRoundedFluentIcon(256);
const png48 = drawRoundedFluentIcon(48);

fs.writeFileSync(path.join(buildDir, 'icon.png'), png512);
fs.writeFileSync(
  path.join(buildDir, 'icon.ico'),
  createIcoFromPngs([
    { size: 256, png: png256 },
    { size: 48, png: png48 },
  ]),
);

// NSIS Header BMP (150x57) — clean white with Fluent blue bottom accent bar
const headerBmp = encodeBmp24(150, 57, (x, y, w, h) => {
  if (y >= h - 4) return [0, 120, 212];
  if (x > w - 42 && y > 10 && y < h - 14) {
    const t = (x - (w - 42)) / 42;
    return [0, Math.round(120 - t * 20), Math.round(212 - t * 30)];
  }
  return [255, 255, 255];
});
fs.writeFileSync(path.join(buildDir, 'installerHeader.bmp'), headerBmp);

// NSIS Sidebar BMP (164x314) — Fluent gradient panel
const sidebarBmp = encodeBmp24(164, 314, (x, y, w, h) => {
  const t = (x / w) * 0.35 + (y / h) * 0.65;
  const r = Math.round(0 + t * 12);
  const g = Math.round(126 - t * 44);
  const b = Math.round(220 - t * 56);
  // Subtle geometric accent ring near center
  const d = Math.hypot(x - w / 2, y - 92);
  if (d >= 26 && d <= 32) return [255, 255, 255];
  if (d < 20) return [32, 152, 238];
  return [r, g, b];
});
fs.writeFileSync(path.join(buildDir, 'installerSidebar.bmp'), sidebarBmp);

console.log('[generate-assets] Generated icon.png, icon.ico, installerHeader.bmp, installerSidebar.bmp in apps/desktop/build/');
