// Draws the add-in icon as PNGs (no image tools needed). Run: npm run icons
import { writeFileSync, mkdirSync } from "node:fs";
import { deflateSync } from "node:zlib";

const BLUE = [24, 90, 189];
const WHITE = [255, 255, 255];

function rrect(x, y, x0, y0, x1, y1, r) {
  const cx = Math.max(x0 + r, Math.min(x, x1 - r));
  const cy = Math.max(y0 + r, Math.min(y, y1 - r));
  return Math.hypot(x - cx, y - cy) <= r && x >= x0 && x <= x1 && y >= y0 && y <= y1;
}

// Layers drawn in order: [test(x,y), colour, alpha]
const layers = [
  [(x, y) => rrect(x, y, 0.04, 0.04, 0.96, 0.96, 0.2), BLUE, 1],
  [(x, y) => rrect(x, y, 0.53, 0.2, 0.79, 0.4, 0.05), WHITE, 0.5],
  [(x, y) => rrect(x, y, 0.21, 0.2, 0.5, 0.4, 0.05), WHITE, 1],
  [(x, y) => rrect(x, y, 0.21, 0.31, 0.79, 0.8, 0.06), WHITE, 1],
  [(x, y, s) => s >= 32 && rrect(x, y, 0.32, 0.47, 0.68, 0.52, 0.02), BLUE, 0.9],
  [(x, y, s) => s >= 32 && rrect(x, y, 0.32, 0.6, 0.58, 0.65, 0.02), BLUE, 0.9],
];

function png(size) {
  const ss = 6;
  const raw = Buffer.alloc(size * (size * 4 + 1));
  for (let py = 0; py < size; py++) {
    raw[py * (size * 4 + 1)] = 0;
    for (let px = 0; px < size; px++) {
      let acc = [0, 0, 0, 0];
      for (let sy = 0; sy < ss; sy++)
        for (let sx = 0; sx < ss; sx++) {
          const x = (px + (sx + 0.5) / ss) / size;
          const y = (py + (sy + 0.5) / ss) / size;
          let c = [0, 0, 0], a = 0;
          for (const [hit, col, al] of layers) {
            if (!hit(x, y, size)) continue;
            c = c.map((v, i) => v * (1 - al) + col[i] * al * 1);
            a = a + al * (1 - a);
            if (al === 1) a = 1;
          }
          acc = [acc[0] + c[0] * a, acc[1] + c[1] * a, acc[2] + c[2] * a, acc[3] + a];
        }
      const n = ss * ss;
      const o = py * (size * 4 + 1) + 1 + px * 4;
      const A = acc[3] / n;
      raw[o] = A ? Math.round(acc[0] / n / A) : 0;
      raw[o + 1] = A ? Math.round(acc[1] / n / A) : 0;
      raw[o + 2] = A ? Math.round(acc[2] / n / A) : 0;
      raw[o + 3] = Math.round(A * 255);
    }
  }
  const chunk = (type, data) => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length);
    const td = Buffer.concat([Buffer.from(type), data]);
    const crc = Buffer.alloc(4);
    crc.writeUInt32BE(crc32(td) >>> 0);
    return Buffer.concat([len, td, crc]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; ihdr[9] = 6; ihdr[10] = 0; ihdr[11] = 0; ihdr[12] = 0;
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", ihdr),
    chunk("IDAT", deflateSync(raw)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

function crc32(buf) {
  let c, crc = 0xffffffff;
  for (let n = 0; n < buf.length; n++) {
    c = (crc ^ buf[n]) & 0xff;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crc = (crc >>> 8) ^ c;
  }
  return crc ^ 0xffffffff;
}

mkdirSync("addin/assets", { recursive: true });
for (const s of [16, 32, 64, 80, 128]) writeFileSync(`addin/assets/icon-${s}.png`, png(s));
console.log("icons written to addin/assets/");
