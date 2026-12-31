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

function clamp(v, lo, hi) {
  return v < lo ? lo : v > hi ? hi : v;
}

function lerp(a, b, t) {
  return a + (b - a) * t;
}

/**
 * Signed distance to a rotated rounded rectangle centered at (cx, cy).
 * Negative inside, positive outside.
 */
function sdRoundedBox(px, py, cx, cy, hw, hh, rad, angleRad = 0) {
  let dx = px - cx;
  let dy = py - cy;
  if (angleRad !== 0) {
    const c = Math.cos(-angleRad);
    const s = Math.sin(-angleRad);
    const rx = dx * c - dy * s;
    const ry = dx * s + dy * c;
    dx = rx;
    dy = ry;
  }
  const qx = Math.abs(dx) - hw + rad;
  const qy = Math.abs(dy) - hh + rad;
  const out = Math.hypot(Math.max(qx, 0), Math.max(qy, 0));
  const inside = Math.min(Math.max(qx, qy), 0);
  return out + inside - rad;
}

/** Signed distance to a rounded rectangle specified by bounds [x0, y0, x1, y1]. */
function sdBoxBounds(px, py, x0, y0, x1, y1, rad) {
  return sdRoundedBox(
    px,
    py,
    (x0 + x1) * 0.5,
    (y0 + y1) * 0.5,
    (x1 - x0) * 0.5,
    (y1 - y0) * 0.5,
    rad,
    0
  );
}

/** Signed distance to a line segment AB. */
function sdSegment(px, py, ax, ay, bx, by) {
  const pax = px - ax;
  const pay = py - ay;
  const bax = bx - ax;
  const bay = by - ay;
  const denom = bax * bax + bay * bay;
  const h = denom > 1e-12 ? clamp((pax * bax + pay * bay) / denom, 0, 1) : 0;
  return Math.hypot(pax - bax * h, pay - bay * h);
}

/** Distance from point (px, py) to a polyline of [[x, y], ...]. */
function sdPolyline(px, py, pts) {
  let best = Infinity;
  for (let i = 0; i < pts.length - 1; i++) {
    const d = sdSegment(px, py, pts[i][0], pts[i][1], pts[i + 1][0], pts[i + 1][1]);
    if (d < best) best = d;
  }
  return best;
}

function buildEllipseArcPts(cx, cy, rx, ry, aStart, aEnd, steps = 18) {
  const pts = [];
  for (let i = 0; i <= steps; i++) {
    const a = lerp(aStart, aEnd, i / steps);
    pts.push([cx + rx * Math.cos(a), cy + ry * Math.sin(a)]);
  }
  return pts;
}

/** Blend (r, g, b in 0..255, alpha in 0..1) over premultiplied-safe float pixel state. */
function blendOver(px, r, g, b, alpha) {
  if (alpha <= 0.0005) return;
  const a = clamp(alpha, 0, 1);
  const inv = 1 - a;
  const outA = a + px.a * inv;
  if (outA <= 1e-6) {
    px.r = 0;
    px.g = 0;
    px.b = 0;
    px.a = 0;
    return;
  }
  px.r = (r * a + px.r * px.a * inv) / outA;
  px.g = (g * a + px.g * px.a * inv) / outA;
  px.b = (b * a + px.b * px.a * inv) / outA;
  px.a = outA;
}

/**
 * Draw Concept 3 ("Floating Fluent Tri-Sheets") main app icon cleanly with
 * subpixel anti-aliased SDF shapes and frosted translucent glass front sheet.
 */
function drawIconRGBA(size) {
  const buf = Buffer.alloc(size * size * 4);
  const aa = 1.15;
  const isTiny = size <= 24;

  // Normalized geometry scaled cleanly with safe margin for rotation & shadows
  const backW = size * 0.215;
  const backH = size * 0.32;
  const backRad = size * 0.055;
  const angle = (14.5 * Math.PI) / 180;
  const backLeftCx = size * 0.34;
  const backRightCx = size * 0.66;
  const backCy = size * 0.49;

  const frontW = size * 0.255;
  const frontH = size * 0.35;
  const frontRad = size * 0.058;
  const frontCx = size * 0.5;
  const frontCy = size * 0.535;

  const shadowSigma = Math.max(1.2, size * 0.042);
  const shadowOffY = size * 0.028;

  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const px = x + 0.5;
      const py = y + 0.5;
      const col = { r: 0, g: 0, b: 0, a: 0 };

      // 1) Back-left Emerald Green Card (Excel)
      const dLeftSh = sdRoundedBox(
        px,
        py - shadowOffY,
        backLeftCx,
        backCy,
        backW,
        backH,
        backRad,
        -angle
      );
      if (dLeftSh < shadowSigma * 2.6) {
        blendOver(col, 15, 23, 42, 0.14 * Math.exp(-Math.max(0, dLeftSh) / (shadowSigma * 0.72)));
      }
      const dLeft = sdRoundedBox(px, py, backLeftCx, backCy, backW, backH, backRad, -angle);
      const covLeft = clamp(0.5 - dLeft / aa, 0, 1);
      if (covLeft > 0) {
        const gt = clamp((py - (backCy - backH)) / (2 * backH), 0, 1);
        let lr = lerp(34, 21, gt);
        let lg = lerp(197, 128, gt);
        let lb = lerp(94, 61, gt);
        // Subtle bevel rim highlight
        if (dLeft > -aa * 1.4 && dLeft <= 0) {
          lr = lerp(lr, 134, 0.35);
          lg = lerp(lg, 239, 0.35);
          lb = lerp(lb, 172, 0.35);
        }
        blendOver(col, lr, lg, lb, covLeft);
      }

      // 2) Back-right Burnt Orange Card (PowerPoint)
      const dRightSh = sdRoundedBox(
        px,
        py - shadowOffY,
        backRightCx,
        backCy,
        backW,
        backH,
        backRad,
        angle
      );
      if (dRightSh < shadowSigma * 2.6) {
        blendOver(col, 15, 23, 42, 0.14 * Math.exp(-Math.max(0, dRightSh) / (shadowSigma * 0.72)));
      }
      const dRight = sdRoundedBox(px, py, backRightCx, backCy, backW, backH, backRad, angle);
      const covRight = clamp(0.5 - dRight / aa, 0, 1);
      if (covRight > 0) {
        const gt = clamp((py - (backCy - backH)) / (2 * backH), 0, 1);
        let rr = lerp(249, 194, gt);
        let rg = lerp(115, 65, gt);
        let rb = lerp(22, 12, gt);
        if (dRight > -aa * 1.4 && dRight <= 0) {
          rr = lerp(rr, 253, 0.35);
          rg = lerp(rg, 186, 0.35);
          rb = lerp(rb, 116, 0.35);
        }
        blendOver(col, rr, rg, rb, covRight);
      }

      // 3) Ambient occlusion shadow cast by front frosted glass card onto back cards & canvas
      const dFrontSh = sdRoundedBox(
        px,
        py - size * 0.02,
        frontCx,
        frontCy,
        frontW,
        frontH,
        frontRad,
        0
      );
      if (dFrontSh < shadowSigma * 2.8) {
        const aoAlpha =
          (col.a > 0.2 ? 0.22 : 0.15) * Math.exp(-Math.max(0, dFrontSh) / (shadowSigma * 0.65));
        blendOver(col, 15, 23, 42, aoAlpha);
      }

      // 4) Front Center Frosted Translucent White Glass Hero Card
      const dFront = sdRoundedBox(px, py, frontCx, frontCy, frontW, frontH, frontRad, 0);
      const covFront = clamp(0.5 - dFront / aa, 0, 1);
      if (covFront > 0) {
        const gt = clamp((py - (frontCy - frontH)) / (2 * frontH), 0, 1);
        const fr = lerp(255, 241, gt);
        const fg = lerp(255, 245, gt);
        const fb = lerp(255, 250, gt);
        // Frosted glass: translucent over back cards (lets soft green/orange bleed through), solid crisp white elsewhere
        const glassOpacity = col.a > 0.05 ? 0.87 : 0.985;
        blendOver(col, fr, fg, fb, covFront * glassOpacity);

        // Crisp subtle glass border (brighter at top)
        if (dFront > -aa * 1.35) {
          const borderCov = covFront * clamp(1 - Math.abs(dFront) / (aa * 1.35), 0, 1);
          const isTopHalf = py < frontCy;
          blendOver(
            col,
            isTopHalf ? 255 : 203,
            isTopHalf ? 255 : 213,
            isTopHalf ? 255 : 225,
            borderCov * (isTopHalf ? 0.8 : 0.72)
          );
        }

        // 5) Royal Blue Top Accent Header Bar on Hero Card
        const headerCx = frontCx;
        const headerCy = frontCy - frontH * (isTiny ? 0.45 : 0.48);
        const headerHw = frontW * (isTiny ? 0.68 : 0.65);
        const headerHh = frontH * (isTiny ? 0.165 : 0.145);
        const headerRad = size * (isTiny ? 0.032 : 0.028);
        const dHead = sdRoundedBox(px, py, headerCx, headerCy, headerHw, headerHh, headerRad, 0);
        const covHead = clamp(0.5 - dHead / aa, 0, 1);
        if (covHead > 0) {
          const ht = clamp((px - (headerCx - headerHw)) / (2 * headerHw), 0, 1);
          blendOver(
            col,
            lerp(37, 29, ht),
            lerp(99, 78, ht),
            lerp(235, 216, ht),
            covHead
          );
        }

        // 6) Two Slate-Gray Minimal Content Lines
        const lineHh = frontH * (isTiny ? 0.072 : 0.056);
        const lineRad = lineHh;
        const line1Hw = frontW * 0.62;
        const line1Cy = frontCy - frontH * 0.06;
        const dL1 = sdRoundedBox(px, py, frontCx, line1Cy, line1Hw, lineHh, lineRad, 0);
        const covL1 = clamp(0.5 - dL1 / aa, 0, 1);
        if (covL1 > 0) {
          blendOver(col, 148, 163, 184, covL1);
        }

        const line2Hw = frontW * 0.44;
        const line2Cx = frontCx - (line1Hw - line2Hw);
        const line2Cy = frontCy + frontH * (isTiny ? 0.24 : 0.18);
        const dL2 = sdRoundedBox(px, py, line2Cx, line2Cy, line2Hw, lineHh, lineRad, 0);
        const covL2 = clamp(0.5 - dL2 / aa, 0, 1);
        if (covL2 > 0) {
          blendOver(col, 148, 163, 184, covL2 * 0.9);
        }
      }

      const idx = (y * size + x) * 4;
      buf[idx] = Math.round(clamp(col.r, 0, 255));
      buf[idx + 1] = Math.round(clamp(col.g, 0, 255));
      buf[idx + 2] = Math.round(clamp(col.b, 0, 255));
      buf[idx + 3] = Math.round(clamp(col.a * 255, 0, 255));
    }
  }
  return buf;
}

function makePng(size, drawFn = drawIconRGBA) {
  const rgba = drawFn(size);
  const raw = Buffer.alloc((size * 4 + 1) * size);
  for (let y = 0; y < size; y++) {
    raw[y * (size * 4 + 1)] = 0;
    rgba.copy(raw, y * (size * 4 + 1) + 1, y * size * 4, (y + 1) * size * 4);
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8;
  ihdr[9] = 6;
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

// Smooth vector stroke glyphs for crisp anti-aliased document badges
const C_ARC = buildEllipseArcPts(0.55, 0.50, 0.36, 0.39, -0.78, -(Math.PI * 2 - 0.78), 22);
const S_TOP_ARC = buildEllipseArcPts(0.50, 0.305, 0.28, 0.195, -0.35, -Math.PI * 1.5, 16);
const S_BOT_ARC = buildEllipseArcPts(0.50, 0.695, 0.28, 0.195, -Math.PI * 0.5, Math.PI * 0.88, 16);
const D_ARC = buildEllipseArcPts(0.46, 0.50, 0.38, 0.40, -Math.PI * 0.5, Math.PI * 0.5, 18);
const P_ARC = buildEllipseArcPts(0.56, 0.325, 0.26, 0.225, -Math.PI * 0.5, Math.PI * 0.5, 16);

function glyphDist(ch, u, v) {
  switch (ch) {
    case "X":
      return Math.min(
        sdSegment(u, v, 0.14, 0.10, 0.86, 0.90),
        sdSegment(u, v, 0.86, 0.10, 0.14, 0.90)
      );
    case "W":
      return sdPolyline(u, v, [
        [0.06, 0.10],
        [0.27, 0.90],
        [0.50, 0.32],
        [0.73, 0.90],
        [0.94, 0.10],
      ]);
    case "P":
      return Math.min(
        sdSegment(u, v, 0.22, 0.10, 0.22, 0.90),
        sdSegment(u, v, 0.22, 0.10, 0.56, 0.10),
        sdSegment(u, v, 0.22, 0.55, 0.56, 0.55),
        sdPolyline(u, v, P_ARC)
      );
    case "C":
      return sdPolyline(u, v, C_ARC);
    case "S":
      return Math.min(sdPolyline(u, v, S_TOP_ARC), sdPolyline(u, v, S_BOT_ARC));
    case "V":
      return sdPolyline(u, v, [
        [0.14, 0.10],
        [0.50, 0.90],
        [0.86, 0.10],
      ]);
    case "M":
      return sdPolyline(u, v, [
        [0.12, 0.90],
        [0.12, 0.10],
        [0.50, 0.62],
        [0.88, 0.10],
        [0.88, 0.90],
      ]);
    case "D":
      return Math.min(
        sdSegment(u, v, 0.18, 0.10, 0.18, 0.90),
        sdSegment(u, v, 0.18, 0.10, 0.46, 0.10),
        sdSegment(u, v, 0.18, 0.90, 0.46, 0.90),
        sdPolyline(u, v, D_ARC)
      );
    default:
      return Infinity;
  }
}

const DOC_THEMES = {
  excel: {
    top: [22, 163, 74],        // #16A34A
    bot: [21, 128, 61],        // #15803D
    soft: [220, 252, 231],     // #DCFCE7
    line: [134, 239, 172],     // #86EFAC
    label16: "X",
    label: "X",
  },
  csv: {
    top: [20, 184, 166],       // #14B8A6
    bot: [13, 148, 136],       // #0D9488
    soft: [204, 251, 241],     // #CCFBF1
    line: [153, 246, 228],     // #99F6E4
    label16: "C",
    label: "CSV",
  },
  word: {
    top: [37, 99, 235],        // #2563EB
    bot: [29, 78, 216],        // #1D4ED8
    soft: [219, 234, 254],     // #DBEAFE
    line: [191, 219, 254],     // #BFDBFE
    label16: "W",
    label: "W",
  },
  ppt: {
    top: [234, 88, 12],        // #EA580C
    bot: [194, 65, 12],        // #C2410C
    soft: [255, 237, 213],     // #FFEDD5
    line: [253, 186, 116],     // #FDBA74
    label16: "P",
    label: "P",
  },
  md: {
    top: [71, 85, 105],        // #475569
    bot: [30, 41, 59],         // #1E293B
    soft: [226, 232, 240],     // #E2E8F0
    line: [148, 163, 184],     // #94A3B8
    label16: "M",
    label: "MD",
  },
};

/**
 * Draw modern Windows 11 Fluent file-type icons:
 * Crisp folded-corner white paper on the right + subtle format motif + overlapping
 * gradient rounded badge on the left with smooth SDF vector typography.
 */
function drawDocIconRGBA(size, kind) {
  const theme = DOC_THEMES[kind];
  const buf = Buffer.alloc(size * size * 4);
  const aa = 1.15;

  // Document sheet geometry (shifted slightly right so badge overhangs cleanly on left)
  const pLeft = size * 0.22;
  const pRight = size * 0.91;
  const pTop = size * 0.06;
  const pBot = size * 0.94;
  const pW = pRight - pLeft;
  const pH = pBot - pTop;
  const pRad = Math.max(1.5, size * 0.065);
  const foldSize = pW * 0.28;
  const foldSplitX = pRight - foldSize;
  const foldSplitY = pTop + foldSize;

  // Left overlapping rounded square badge
  const bLeft = size * 0.05;
  const bRight = size * 0.54;
  const bTop = size * 0.33;
  const bBot = size * 0.78;
  const bRad = Math.max(1.8, size * 0.08);

  const shadowSigma = Math.max(1.0, size * 0.032);
  const labelText = size <= 16 ? theme.label16 : theme.label;

  function sdPageSheet(px, py) {
    const dBox = sdBoxBounds(px, py, pLeft, pTop, pRight, pBot, pRad);
    // Diagonal cut plane for top-right dog-ear
    const dCut = (px - foldSplitX - (py - pTop)) * Math.SQRT1_2;
    return Math.max(dBox, dCut);
  }

  function sdMotif(px, py) {
    // Area visible cleanly to the right of badge (nx in 0.56..0.84, ny in 0.36..0.76)
    const x0 = pLeft + pW * 0.39;
    const x1 = pRight - pW * 0.11;
    const y0 = pTop + pH * 0.35;
    const y1 = pBot - pH * 0.18;
    const mx = (px - x0) / (x1 - x0);
    const my = (py - y0) / (y1 - y0);
    if (mx < -0.1 || mx > 1.1 || my < -0.1 || my > 1.1) return null;

    if (kind === "excel") {
      // Clean 2x3 light-green cells grid on right side of page
      const cols = 2;
      const rows = 3;
      const gap = 0.08;
      const cw = (1 - gap) / cols;
      const ch = (1 - gap * 2) / rows;
      let best = Infinity;
      let headerCell = false;
      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          const cx0 = c * (cw + gap);
          const cy0 = r * (ch + gap);
          const d = sdBoxBounds(mx, my, cx0, cy0, cx0 + cw, cy0 + ch, 0.05) * (x1 - x0);
          if (d < best) {
            best = d;
            headerCell = r === 0;
          }
        }
      }
      return { dist: best, color: headerCell ? theme.line : theme.soft };
    }

    if (kind === "csv") {
      // 3 data rows x 2 capsules
      let best = Infinity;
      for (let r = 0; r < 3; r++) {
        const ry0 = 0.08 + r * 0.32;
        const d1 = sdBoxBounds(mx, my, 0.0, ry0, 0.44, ry0 + 0.15, 0.07) * (x1 - x0);
        const d2 = sdBoxBounds(mx, my, 0.54, ry0, 1.0, ry0 + 0.15, 0.07) * (x1 - x0);
        best = Math.min(best, d1, d2);
      }
      return { dist: best, color: theme.line };
    }

    if (kind === "word") {
      // 4 crisp paragraph lines
      const lens = [0.95, 0.88, 0.95, 0.65];
      let best = Infinity;
      for (let r = 0; r < lens.length; r++) {
        const ry0 = 0.05 + r * 0.25;
        const d = sdBoxBounds(mx, my, 0.02, ry0, lens[r], ry0 + 0.11, 0.055) * (x1 - x0);
        best = Math.min(best, d);
      }
      return { dist: best, color: [203, 213, 225] };
    }

    if (kind === "ppt") {
      // Mini slide chart card with 3 bars
      const cardD = sdBoxBounds(mx, my, 0.0, 0.04, 1.0, 0.94, 0.08) * (x1 - x0);
      const b1 = sdBoxBounds(mx, my, 0.16, 0.48, 0.34, 0.80, 0.03) * (x1 - x0);
      const b2 = sdBoxBounds(mx, my, 0.42, 0.24, 0.60, 0.80, 0.03) * (x1 - x0);
      const b3 = sdBoxBounds(mx, my, 0.68, 0.56, 0.86, 0.80, 0.03) * (x1 - x0);
      const barsD = Math.min(b1, b2, b3);
      if (barsD < aa) {
        return { dist: barsD, color: theme.line };
      }
      return { dist: cardD, color: theme.soft };
    }

    // md: top accent heading bar + code bars
    const hd = sdBoxBounds(mx, my, 0.02, 0.06, 0.72, 0.21, 0.06) * (x1 - x0);
    const l1 = sdBoxBounds(mx, my, 0.02, 0.34, 0.96, 0.45, 0.05) * (x1 - x0);
    const l2 = sdBoxBounds(mx, my, 0.12, 0.55, 0.88, 0.66, 0.05) * (x1 - x0);
    const l3 = sdBoxBounds(mx, my, 0.12, 0.76, 0.68, 0.87, 0.05) * (x1 - x0);
    if (hd < aa) return { dist: hd, color: theme.line };
    return { dist: Math.min(l1, l2, l3), color: [203, 213, 225] };
  }

  function glyphAlphaAt(px, py) {
    const bw = bRight - bLeft;
    const bh = bBot - bTop;
    const n = labelText.length;
    const padX = n === 1 ? bw * 0.28 : n === 2 ? bw * 0.16 : bw * 0.10;
    const padY = n === 1 ? bh * 0.25 : n === 2 ? bh * 0.30 : bh * 0.34;
    const gx0 = bLeft + padX;
    const gx1 = bRight - padX;
    const gy0 = bTop + padY;
    const gy1 = bBot - padY;
    const totalW = gx1 - gx0;
    const totalH = gy1 - gy0;
    const gapRatio = n === 1 ? 0 : n === 2 ? 0.14 : 0.13;
    const slotW = totalW / (n + (n - 1) * gapRatio);
    const stepW = slotW * (1 + gapRatio);

    if (px < gx0 - 3 || px > gx1 + 3 || py < gy0 - 3 || py > gy1 + 3) return 0;

    let minDist = Infinity;
    for (let i = 0; i < n; i++) {
      const cx0 = gx0 + i * stepW;
      const u = (px - cx0) / slotW;
      const v = (py - gy0) / totalH;
      if (u < -0.35 || u > 1.35 || v < -0.35 || v > 1.35) continue;
      const dNorm = glyphDist(labelText[i], u, v);
      const dPx = dNorm * Math.min(slotW, totalH);
      if (dPx < minDist) minDist = dPx;
    }

    const strokeRadius =
      n === 1
        ? Math.max(1.0, size * 0.025)
        : n === 2
          ? Math.max(0.85, size * 0.017)
          : Math.max(0.75, size * 0.013);
    return clamp(0.5 - (minDist - strokeRadius) / aa, 0, 1);
  }

  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const px = x + 0.5;
      const py = y + 0.5;
      const col = { r: 0, g: 0, b: 0, a: 0 };

      // 1) Page shadow
      const dPageSh = sdPageSheet(px, py - size * 0.024);
      if (dPageSh < shadowSigma * 2.5) {
        blendOver(col, 15, 23, 42, 0.14 * Math.exp(-Math.max(0, dPageSh) / (shadowSigma * 0.65)));
      }

      // 2) White folded-corner page sheet
      const dPage = sdPageSheet(px, py);
      const covPage = clamp(0.5 - dPage / aa, 0, 1);
      if (covPage > 0) {
        const gt = clamp((py - pTop) / pH, 0, 1);
        blendOver(col, lerp(255, 246, gt), lerp(255, 249, gt), lerp(255, 253, gt), covPage);

        // Motif inside page
        const m = sdMotif(px, py);
        if (m) {
          const covM = covPage * clamp(0.5 - m.dist / aa, 0, 1);
          if (covM > 0) {
            blendOver(col, m.color[0], m.color[1], m.color[2], covM);
          }
        }

        // Dog-ear shadow cast onto page below fold
        if (px > foldSplitX - shadowSigma && py < foldSplitY + shadowSigma * 2) {
          const dFoldBox = Math.max(foldSplitX - px, py - foldSplitY);
          if (dFoldBox > 0 && dFoldBox < shadowSigma * 1.4 && px <= pRight) {
            blendOver(
              col,
              15,
              23,
              42,
              covPage * 0.09 * Math.exp(-dFoldBox / (shadowSigma * 0.45))
            );
          }
        }

        // Crisp subtle border around page
        if (dPage > -aa * 1.25) {
          const borderCov = covPage * clamp(1 - Math.abs(dPage) / (aa * 1.25), 0, 1);
          blendOver(col, 203, 213, 225, borderCov * 0.85);
        }

        // Folded dog-ear flap (in top-right triangle bounded by foldSplitX..pRight, pTop..foldSplitY)
        const dFlapRect = sdBoxBounds(px, py, foldSplitX, pTop, pRight, foldSplitY, 0);
        const dFlapCut = Math.max(
          dFlapRect,
          (foldSplitX - px + (py - pTop) - foldSize) * 0.1 // handled by page diag
        );
        void dFlapCut;
        if (px >= foldSplitX - aa && py <= foldSplitY + aa) {
          const dDiag = (foldSplitX - px + (py - pTop)) * Math.SQRT1_2;
          // Inside triangle below-left of cut diagonal & inside box [foldSplitX, pTop..foldSplitY]
          const dFlap = Math.max(foldSplitX - px, py - foldSplitY, dDiag < 0 ? -dDiag : -Infinity);
          // Wait: cut plane for page was (px - foldSplitX) - (py - pTop) <= 0.
          // Flap fills the inner right-triangle: px >= foldSplitX, py <= foldSplitY, (px - foldSplitX) - (py - pTop) <= 0
          const dInnerDiag = ((px - foldSplitX) - (py - pTop)) * Math.SQRT1_2;
          const dTri = Math.max(foldSplitX - px, py - foldSplitY, dInnerDiag);
          const covFlap = covPage * clamp(0.5 - dTri / aa, 0, 1);
          if (covFlap > 0) {
            blendOver(col, 226, 232, 240, covFlap);
            if (Math.abs(dTri) < aa * 1.1) {
              blendOver(col, 203, 213, 225, covFlap * 0.5);
            }
          }
          void dFlap;
        }
      }

      // 3) Soft shadow cast by left colored badge onto page
      const dBadgeSh = sdBoxBounds(px - size * 0.015, py - size * 0.025, bLeft, bTop, bRight, bBot, bRad);
      if (dBadgeSh < shadowSigma * 2.5) {
        const shAlpha = (col.a > 0.2 ? 0.24 : 0.15) * Math.exp(-Math.max(0, dBadgeSh) / (shadowSigma * 0.6));
        blendOver(col, 15, 23, 42, shAlpha);
      }

      // 4) Left Overlapping Colored Rounded Badge
      const dBadge = sdBoxBounds(px, py, bLeft, bTop, bRight, bBot, bRad);
      const covBadge = clamp(0.5 - dBadge / aa, 0, 1);
      if (covBadge > 0) {
        const bt = clamp((py - bTop) / (bBot - bTop), 0, 1);
        blendOver(
          col,
          lerp(theme.top[0], theme.bot[0], bt),
          lerp(theme.top[1], theme.bot[1], bt),
          lerp(theme.top[2], theme.bot[2], bt),
          covBadge
        );
        // Top inner edge highlight
        if (dBadge > -aa * 1.2 && py < (bTop + bBot) * 0.5) {
          blendOver(col, 255, 255, 255, covBadge * 0.28);
        }
        // 5) Crisp vector glyph
        const ga = glyphAlphaAt(px, py);
        if (ga > 0) {
          blendOver(col, 255, 255, 255, covBadge * ga);
        }
      }

      const idx = (y * size + x) * 4;
      buf[idx] = Math.round(clamp(col.r, 0, 255));
      buf[idx + 1] = Math.round(clamp(col.g, 0, 255));
      buf[idx + 2] = Math.round(clamp(col.b, 0, 255));
      buf[idx + 3] = Math.round(clamp(col.a * 255, 0, 255));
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
  header.writeUInt16LE(0, 0);
  header.writeUInt16LE(1, 2);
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
