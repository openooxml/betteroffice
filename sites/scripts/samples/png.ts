import { zlibSync } from 'fflate';

type Color = [number, number, number];

function crc32(bytes: Uint8Array): number {
  let crc = ~0;
  for (const byte of bytes) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit += 1) crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
  }
  return ~crc >>> 0;
}

function chunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(data.length + 12);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length);
  out.set(new TextEncoder().encode(type), 4);
  out.set(data, 8);
  view.setUint32(data.length + 8, crc32(out.subarray(4, data.length + 8)));
  return out;
}

export function png(
  width: number,
  height: number,
  pixel: (x: number, y: number) => Color,
): Uint8Array {
  const rows = new Uint8Array(height * (width * 3 + 1));
  const samples = [0.25, 0.75];
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const colors = samples.flatMap((dy) => samples.map((dx) => pixel(x + dx, y + dy)));
      const at = y * (width * 3 + 1) + 1 + x * 3;
      for (let c = 0; c < 3; c += 1) {
        rows[at + c] = Math.round(colors.reduce((sum, color) => sum + color[c], 0) / 4);
      }
    }
  }
  const header = new Uint8Array(13);
  const view = new DataView(header.buffer);
  view.setUint32(0, width);
  view.setUint32(4, height);
  header.set([8, 2, 0, 0, 0], 8);
  const pieces = [
    Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk('IHDR', header),
    chunk('IDAT', zlibSync(rows, { level: 9 })),
    chunk('IEND', new Uint8Array()),
  ];
  const out = new Uint8Array(pieces.reduce((sum, piece) => sum + piece.length, 0));
  let offset = 0;
  for (const piece of pieces) {
    out.set(piece, offset);
    offset += piece.length;
  }
  return out;
}

export function hillsAtDawn(): Uint8Array {
  return png(960, 640, (x, y) => {
    const sun = Math.hypot(x - 690, y - 235);
    if (y > 520 + 34 * Math.sin(x / 150 + 1)) return [38, 70, 72];
    if (y > 430 + 52 * Math.sin(x / 190 + 3)) return [68, 112, 112];
    if (y > 350 + 46 * Math.sin(x / 240)) return [138, 170, 165];
    if (sun < 74) return [240, 190, 128];
    const t = y / 420;
    return [246 - 8 * t, 236 - 26 * t, 222 - 44 * t];
  });
}

export function floorPlan(): Uint8Array {
  const rooms: [number, number, number, number, Color][] = [
    [70, 70, 430, 330, [214, 226, 223]],
    [70, 330, 430, 570, [240, 226, 206]],
    [430, 70, 890, 250, [233, 236, 238]],
    [430, 250, 890, 570, [250, 248, 243]],
  ];
  const doors: [number, number, number, number][] = [
    [418, 170, 442, 230],
    [418, 420, 442, 490],
    [610, 238, 700, 262],
    [600, 558, 720, 582],
  ];
  return png(960, 640, (x, y) => {
    if (doors.some(([l, t, r, b]) => x > l && x < r && y > t && y < b)) return [250, 248, 243];
    for (const [l, t, r, b, color] of rooms) {
      if (x < l - 8 || x > r + 8 || y < t - 8 || y > b + 8) continue;
      const inside = x > l + 8 && x < r - 8 && y > t + 8 && y < b - 8;
      if (!inside) return [31, 42, 55];
      const table = [560, 660, 760].some((cx) => Math.hypot(x - cx, y - 410) < 30);
      if (table) return [201, 135, 75];
      if (x > 110 && x < 390 && y > 105 && y < 145) return [47, 93, 98];
      return color;
    }
    return [250, 248, 243];
  });
}
