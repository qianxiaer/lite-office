import fs from "node:fs";
import path from "node:path";
import zlib from "node:zlib";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const iconsDir = path.resolve(__dirname, "../src-tauri/icons");
fs.mkdirSync(iconsDir, { recursive: true });

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type, data) {
  const typeBuf = Buffer.from(type, "ascii");
  const lenBuf = Buffer.alloc(4);
  lenBuf.writeUInt32BE(data.length, 0);
  const crcInput = Buffer.concat([typeBuf, data]);
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(crcInput), 0);
  return Buffer.concat([lenBuf, typeBuf, data, crcBuf]);
}

function drawIconRGBA(size) {
  const buf = Buffer.alloc(size * size * 4);
  const r = size * 0.2;
  const cx = size / 2;
  const cy = size / 2;

  function insideRoundRect(x, y, x0, y0, x1, y1, rad) {
    const px = Math.max(x0 + rad, Math.min(x1 - rad, x));
    const py = Math.max(y0 + rad, Math.min(y1 - rad, y));
    return (x - px) ** 2 + (y - py) ** 2 <= rad * rad;
  }

  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const idx = (y * size + x) * 4;
      const inBg = insideRoundRect(x + 0.5, y + 0.5, 0, 0, size, size, r);
      if (!inBg) {
        buf[idx + 3] = 0;
        continue;
      }
      // Subtle slate-blue vertical gradient (no neon purple)
      const t = y / size;
      let cr = Math.round(29 + (21 - 29) * t);
      let cg = Math.round(78 + (101 - 78) * t);
      let cb = Math.round(216 + (168 - 216) * t);
      let ca = 255;

      // White document card inside
      const padX = size * 0.24;
      const padTop = size * 0.17;
      const padBot = size * 0.83;
      const cardR = size * 0.06;
      const inCard = insideRoundRect(
        x + 0.5,
        y + 0.5,
        padX,
        padTop,
        size - padX,
        padBot,
        cardR
      );
      if (inCard) {
        cr = 255;
        cg = 255;
        cb = 255;
        // Green spreadsheet strip on left side bottom
        const nx = (x - padX) / (size - 2 * padX);
        const ny = (y - padTop) / (padBot - padTop);
        if (ny > 0.18 && ny < 0.28 && nx > 0.16 && nx < 0.84) {
          cr = 29;
          cg = 78;
          cb = 216;
        } else if (ny > 0.38 && ny < 0.46 && nx > 0.16 && nx < 0.72) {
          cr = 148;
          cg = 163;
          cb = 184;
        } else if (ny > 0.56 && ny < 0.84 && nx > 0.16 && nx < 0.84) {
          // Mini 2x2 table mark
          const gx = (nx - 0.16) / 0.68;
          const gy = (ny - 0.56) / 0.28;
          if (
            Math.abs(gx - 0.5) < 0.035 ||
            Math.abs(gy - 0.5) < 0.08 ||
            gx < 0.05 ||
            gx > 0.95 ||
            gy < 0.1 ||
            gy > 0.9
          ) {
            cr = 21;
            cg = 128;
            cb = 61;
          } else if (gy < 0.5 && gx < 0.5) {
            cr = 220;
            cg = 252;
            cb = 231;
          } else {
            cr = 241;
            cg = 245;
            cb = 249;
          }
        }
      }
      // Avoid unused var lint mental warning
      if (cx < 0 && cy < 0) ca = 255;

      buf[idx] = cr;
      buf[idx + 1] = cg;
      buf[idx + 2] = cb;
      buf[idx + 3] = ca;
    }
  }
  return buf;
}

function makePng(size) {
  const rgba = drawIconRGBA(size);
  const raw = Buffer.alloc((size * 4 + 1) * size);
  for (let y = 0; y < size; y++) {
    raw[y * (size * 4 + 1)] = 0; // filter type 0
    rgba.copy(raw, y * (size * 4 + 1) + 1, y * size * 4, (y + 1) * size * 4);
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;
  const idat = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    pngChunk("IHDR", ihdr),
    pngChunk("IDAT", idat),
    pngChunk("IEND", Buffer.alloc(0)),
  ]);
}

function makeIco(pngBuffers) {
  const count = pngBuffers.length;
  const header = Buffer.alloc(6);
  header.writeUInt16LE(0, 0); // reserved
  header.writeUInt16LE(1, 2); // icon type
  header.writeUInt16LE(count, 4);
  const dir = Buffer.alloc(16 * count);
  let offset = 6 + 16 * count;
  pngBuffers.forEach(({ size, data }, i) => {
    const base = i * 16;
    dir[base] = size >= 256 ? 0 : size;
    dir[base + 1] = size >= 256 ? 0 : size;
    dir[base + 2] = 0;
    dir[base + 3] = 0;
    dir.writeUInt16LE(1, base + 4);
    dir.writeUInt16LE(32, base + 6);
    dir.writeUInt32LE(data.length, base + 8);
    dir.writeUInt32LE(offset, base + 12);
    offset += data.length;
  });
  return Buffer.concat([header, dir, ...pngBuffers.map((p) => p.data)]);
}

const p16 = makePng(16);
const p32 = makePng(32);
const p48 = makePng(48);
const p128 = makePng(128);
const p256 = makePng(256);

fs.writeFileSync(path.join(iconsDir, "32x32.png"), p32);
fs.writeFileSync(path.join(iconsDir, "128x128.png"), p128);
fs.writeFileSync(path.join(iconsDir, "128x128@2x.png"), p256);
fs.writeFileSync(path.join(iconsDir, "icon.png"), p256);
fs.writeFileSync(
  path.join(iconsDir, "icon.ico"),
  makeIco([
    { size: 16, data: p16 },
    { size: 32, data: p32 },
    { size: 48, data: p48 },
    { size: 256, data: p256 },
  ])
);
console.log("Icons generated in", iconsDir);
