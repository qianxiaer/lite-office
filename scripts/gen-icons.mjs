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

function makePng(size, drawFn = drawIconRGBA) {
  const rgba = drawFn(size);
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

// 5x7 crisp bitmap font for document badge glyphs
const FONT_5X7 = {
  X: ["10001", "10001", "01010", "00100", "01010", "10001", "10001"],
  W: ["10001", "10001", "10001", "10101", "10101", "11011", "10001"],
  P: ["11110", "10001", "10001", "11110", "10000", "10000", "10000"],
  C: ["01110", "10001", "10000", "10000", "10000", "10001", "01110"],
  S: ["01111", "10000", "10000", "01110", "00001", "00001", "11110"],
  V: ["10001", "10001", "10001", "10001", "01010", "01010", "00100"],
  M: ["10001", "11011", "10101", "10101", "10001", "10001", "10001"],
  D: ["11100", "10010", "10001", "10001", "10001", "10010", "11100"],
};

const DOC_THEMES = {
  excel: {
    primary: [21, 128, 61],     // #15803D
    dark: [22, 101, 52],        // #166534
    soft: [220, 252, 231],      // #DCFCE7
    fold: [187, 247, 208],      // #BBF7D0
    label16: "X",
    label: "X",
  },
  csv: {
    primary: [13, 148, 136],    // #0D9488
    dark: [15, 118, 110],       // #0F766E
    soft: [204, 251, 241],      // #CCFBF1
    fold: [153, 246, 228],      // #99F6E4
    label16: "C",
    label: "CSV",
  },
  word: {
    primary: [29, 78, 216],     // #1D4ED8
    dark: [30, 64, 175],        // #1E40AF
    soft: [219, 234, 254],      // #DBEAFE
    fold: [191, 219, 254],      // #BFDBFE
    label16: "W",
    label: "W",
  },
  ppt: {
    primary: [194, 65, 12],     // #C2410C
    dark: [154, 52, 18],        // #9A3412
    soft: [255, 237, 213],      // #FFEDD5
    fold: [254, 215, 170],      // #FED7AA
    label16: "P",
    label: "P",
  },
  md: {
    primary: [51, 65, 85],      // #334155
    dark: [15, 118, 110],       // #0F766E
    soft: [226, 232, 240],      // #E2E8F0
    fold: [203, 213, 225],      // #CBD5E1
    label16: "M",
    label: "MD",
  },
};

function drawDocIconRGBA(size, kind) {
  const theme = DOC_THEMES[kind];
  const buf = Buffer.alloc(size * size * 4);
  const left = size * 0.12;
  const right = size * 0.88;
  const top = size * 0.06;
  const bottom = size * 0.94;
  const w = right - left;
  const h = bottom - top;
  const foldSize = w * 0.28;
  const rad = Math.max(1.2, size * 0.06);
  const borderW = Math.max(1.0, size * 0.032);
  const labelText = size <= 16 ? theme.label16 : theme.label;

  function insidePage(px, py, margin = 0) {
    const x0 = left + margin;
    const x1 = right - margin;
    const y0 = top + margin;
    const y1 = bottom - margin;
    if (px < x0 || px > x1 || py < y0 || py > y1) return false;
    // Cut top-right corner for folded dog-ear
    const foldEdge = (px - (right - foldSize)) + (top + foldSize - py);
    if (px > right - foldSize && py < top + foldSize && px - (right - foldSize) > py - top) {
      return false;
    }
    void foldEdge;
    // Rounded bottom corners + top-left corner
    const cx0 = x0 + rad;
    const cy0 = y0 + rad;
    const cy1 = y1 - rad;
    const cx1 = x1 - rad;
    if (px < cx0 && py < cy0) return (px - cx0) ** 2 + (py - cy0) ** 2 <= rad * rad;
    if (px < cx0 && py > cy1) return (px - cx0) ** 2 + (py - cy1) ** 2 <= rad * rad;
    if (px > cx1 && py > cy1) return (px - cx1) ** 2 + (py - cy1) ** 2 <= rad * rad;
    return true;
  }

  function hitGlyph(nx, ny) {
    // Glyph lives inside bottom colored pill: nx in [0.14, 0.86], ny in [0.56, 0.90]
    const bx0 = 0.14;
    const bx1 = 0.86;
    const by0 = 0.59;
    const by1 = 0.88;
    if (nx < bx0 || nx > bx1 || ny < by0 || ny > by1) return false;
    const nChars = labelText.length;
    const totalCols = nChars * 5 + (nChars - 1) * 1.4;
    const availW = bx1 - bx0;
    const availH = by1 - by0;
    // Keep aspect ratio reasonable inside pill
    const pillAspect = (availW * w) / (availH * h);
    const glyphAspect = totalCols / 7;
    let drawW = availW * 0.78;
    let drawH = availH * 0.72;
    if (pillAspect > glyphAspect) {
      drawW = drawH * glyphAspect * (h / w);
    } else {
      drawH = (drawW / glyphAspect) * (w / h);
    }
    const gx0 = (bx0 + bx1 - drawW) / 2;
    const gy0 = (by0 + by1 - drawH) / 2;
    const u = (nx - gx0) / drawW;
    const v = (ny - gy0) / drawH;
    if (u < 0 || u >= 1 || v < 0 || v >= 1) return false;
    const colF = u * totalCols;
    const rowIdx = Math.min(6, Math.max(0, Math.floor(v * 7)));
    const charStep = 6.4;
    const charIdx = Math.floor(colF / charStep);
    if (charIdx < 0 || charIdx >= nChars) return false;
    const localCol = colF - charIdx * charStep;
    if (localCol >= 5.0) return false;
    const colIdx = Math.min(4, Math.max(0, Math.floor(localCol)));
    const glyph = FONT_5X7[labelText[charIdx]];
    return glyph && glyph[rowIdx][colIdx] === "1";
  }

  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const idx = (y * size + x) * 4;
      const px = x + 0.5;
      const py = y + 0.5;
      if (!insidePage(px, py, 0)) {
        buf[idx + 3] = 0;
        continue;
      }

      const nx = (px - left) / w;
      const ny = (py - top) / h;
      const isBorder = !insidePage(px, py, borderW);
      const inFold = px >= right - foldSize && py <= top + foldSize;

      let cr = 255;
      let cg = 255;
      let cb = 255;

      if (inFold) {
        [cr, cg, cb] = theme.fold;
      } else if (isBorder) {
        [cr, cg, cb] = [148, 163, 184];
      } else if (ny >= 0.54 && ny <= 0.93 && nx >= 0.08 && nx <= 0.92) {
        // Bottom colored badge pill
        const pr = 0.07;
        const dx = nx < 0.08 + pr ? 0.08 + pr - nx : nx > 0.92 - pr ? nx - (0.92 - pr) : 0;
        const dy = ny < 0.54 + pr ? 0.54 + pr - ny : ny > 0.93 - pr ? ny - (0.93 - pr) : 0;
        if (dx * dx + dy * dy <= pr * pr) {
          if (hitGlyph(nx, ny)) {
            cr = 255;
            cg = 255;
            cb = 255;
          } else {
            const grad = (ny - 0.54) / 0.39;
            cr = Math.round(theme.primary[0] * (1 - grad * 0.22) + theme.dark[0] * grad * 0.22);
            cg = Math.round(theme.primary[1] * (1 - grad * 0.22) + theme.dark[1] * grad * 0.22);
            cb = Math.round(theme.primary[2] * (1 - grad * 0.22) + theme.dark[2] * grad * 0.22);
          }
        }
      } else if (nx >= 0.16 && nx <= 0.80 && ny >= 0.18 && ny <= 0.48) {
        // Format-specific upper silhouette
        if (kind === "excel") {
          const gx = (nx - 0.16) / 0.64;
          const gy = (ny - 0.18) / 0.30;
          if (gx < 0.08 || gx > 0.92 || gy < 0.12 || gy > 0.88 || Math.abs(gx - 0.5) < 0.045 || Math.abs(gy - 0.5) < 0.08) {
            [cr, cg, cb] = theme.primary;
          } else {
            [cr, cg, cb] = theme.soft;
          }
        } else if (kind === "csv") {
          if ((ny > 0.20 && ny < 0.26) || (ny > 0.31 && ny < 0.37) || (ny > 0.41 && ny < 0.47)) {
            const split1 = Math.abs(nx - 0.38) < 0.025;
            const split2 = Math.abs(nx - 0.60) < 0.025;
            [cr, cg, cb] = split1 || split2 ? [255, 255, 255] : theme.primary;
          }
        } else if (kind === "word") {
          if (
            (ny > 0.19 && ny < 0.25 && nx < 0.64) ||
            (ny > 0.30 && ny < 0.36 && nx < 0.80) ||
            (ny > 0.41 && ny < 0.47 && nx < 0.72)
          ) {
            [cr, cg, cb] = ny < 0.26 ? theme.primary : [100, 116, 139];
          }
        } else if (kind === "ppt") {
          // Mini slide rectangle + bar chart
          const rx = (nx - 0.18) / 0.62;
          const ry = (ny - 0.18) / 0.29;
          if (rx >= 0 && rx <= 1 && ry >= 0 && ry <= 1) {
            if (rx < 0.08 || rx > 0.92 || ry < 0.12 || ry > 0.88) {
              [cr, cg, cb] = theme.primary;
            } else if ((rx > 0.20 && rx < 0.36 && ry > 0.45) || (rx > 0.44 && rx < 0.60 && ry > 0.25) || (rx > 0.68 && rx < 0.84 && ry > 0.55)) {
              [cr, cg, cb] = theme.primary;
            } else {
              [cr, cg, cb] = theme.soft;
            }
          }
        } else if (kind === "md") {
          // Heading bar + code lines
          if (ny > 0.20 && ny < 0.27 && nx < 0.55) {
            [cr, cg, cb] = theme.dark;
          } else if (
            (ny > 0.32 && ny < 0.37 && nx > 0.22 && nx < 0.78) ||
            (ny > 0.41 && ny < 0.46 && nx > 0.22 && nx < 0.66)
          ) {
            [cr, cg, cb] = [100, 116, 139];
          }
        }
      }

      buf[idx] = cr;
      buf[idx + 1] = cg;
      buf[idx + 2] = cb;
      buf[idx + 3] = 255;
    }
  }
  return buf;
}

function makeDocIco(kind) {
  return makeIco([
    { size: 16, data: makePng(16, (s) => drawDocIconRGBA(s, kind)) },
    { size: 32, data: makePng(32, (s) => drawDocIconRGBA(s, kind)) },
    { size: 48, data: makePng(48, (s) => drawDocIconRGBA(s, kind)) },
    { size: 256, data: makePng(256, (s) => drawDocIconRGBA(s, kind)) },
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

const docIconFiles = [
  ["icon-excel.ico", "excel"],
  ["icon-csv.ico", "csv"],
  ["icon-word.ico", "word"],
  ["icon-ppt.ico", "ppt"],
  ["icon-md.ico", "md"],
];
for (const [fileName, kind] of docIconFiles) {
  fs.writeFileSync(path.join(iconsDir, fileName), makeDocIco(kind));
}
console.log("Icons generated in", iconsDir);
