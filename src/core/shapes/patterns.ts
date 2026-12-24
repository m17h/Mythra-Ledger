/** The 48 preset patterns of DrawingML as 8 x 8 px tiles. */

const BAYER = [0, 32, 8, 40, 2, 34, 10, 42, 48, 16, 56, 24, 50, 18, 58, 26, 12, 44, 4, 36, 14, 46, 6, 38, 60, 28, 52, 20, 62, 30, 54, 22, 3, 35, 11, 43, 1, 33, 9, 41, 51, 19, 59, 27, 49, 17, 57, 25, 15, 47, 7, 39, 13, 45, 5, 37, 63, 31, 55, 23, 61, 29, 53, 21]
const m = (n: number, k: number) => ((n % k) + k) % k
const down = (every: number, wide: number) => (x: number, y: number) => m(x - y, every) < wide
const up = (every: number, wide: number) => (x: number, y: number) => m(x + y, every) < wide
const rows = (...bits: number[]) => (x: number, y: number) => ((bits[y] >> (7 - x)) & 1) === 1

const TILE: Record<string, (x: number, y: number) => boolean> = {
  horz: (_, y) => y === 0, vert: (x) => x === 0, ltHorz: (_, y) => y % 4 === 0, ltVert: (x) => x % 4 === 0, dkHorz: (_, y) => y % 4 < 2, dkVert: (x) => x % 4 < 2, narHorz: (_, y) => y % 2 === 0, narVert: (x) => x % 2 === 0,
  dashHorz: rows(0xf0, 0, 0, 0, 0x0f, 0, 0, 0), dashVert: rows(0x80, 0x80, 0x80, 0x80, 0x08, 0x08, 0x08, 0x08),
  cross: (x, y) => x === 0 || y === 0, dnDiag: down(8, 1), upDiag: up(8, 1), ltDnDiag: down(4, 1), ltUpDiag: up(4, 1), dkDnDiag: down(4, 2), dkUpDiag: up(4, 2), wdDnDiag: down(8, 3), wdUpDiag: up(8, 3),
  dashDnDiag: (x, y) => y % 8 < 4 && m(x - y, 4) === 0, dashUpDiag: (x, y) => y % 8 < 4 && m(x + y, 4) === 3,
  diagCross: (x, y) => m(x - y, 8) === 0 || m(x + y, 8) === 0, smCheck: (x, y) => ((x >> 1) + (y >> 1)) % 2 === 0, lgCheck: (x, y) => ((x >> 2) + (y >> 2)) % 2 === 0,
  smGrid: (x, y) => x % 4 === 0 || y % 4 === 0, lgGrid: (x, y) => x === 0 || y === 0, dotGrid: (x, y) => (x === 0 && y % 2 === 0) || (y === 0 && x % 2 === 0),
  smConfetti: rows(0x80, 0x08, 0x40, 0x02, 0x10, 0x01, 0x20, 0x04), lgConfetti: rows(0xb1, 0x30, 0x03, 0x1b, 0xd8, 0xc0, 0x0c, 0x8d),
  horzBrick: rows(0xff, 0x80, 0x80, 0x80, 0xff, 0x08, 0x08, 0x08), diagBrick: rows(0x01, 0x02, 0x04, 0x08, 0x18, 0x24, 0x42, 0x81),
  solidDmnd: rows(0x10, 0x38, 0x7c, 0xfe, 0x7c, 0x38, 0x10, 0), openDmnd: rows(0x82, 0x44, 0x28, 0x10, 0x28, 0x44, 0x82, 0x01), dotDmnd: rows(0x80, 0, 0x22, 0, 0x08, 0, 0x22, 0),
  plaid: rows(0xaa, 0x55, 0xaa, 0x55, 0xf0, 0xf0, 0xf0, 0xf0), sphere: rows(0x77, 0x89, 0x8f, 0x8f, 0x77, 0x98, 0xf8, 0xf8), weave: rows(0x88, 0x54, 0x22, 0x45, 0x88, 0x14, 0x22, 0x51),
  divot: rows(0, 0x10, 0x08, 0x10, 0, 0x01, 0x80, 0x01), shingle: rows(0x03, 0x84, 0x48, 0x30, 0x0c, 0x02, 0x01, 0x01), wave: rows(0, 0x18, 0x25, 0xc0, 0, 0x18, 0x25, 0xc0), trellis: rows(0xff, 0x66, 0xff, 0x99, 0xff, 0x66, 0xff, 0x99), zigZag: rows(0x81, 0x42, 0x24, 0x18, 0x81, 0x42, 0x24, 0x18)
}

/** Foreground of a pattern's tile as SVG path data. */
export function patternPath(name: string): string {
  const pct = /^pct(\d+)$/.exec(name), on = pct ? (x: number, y: number) => BAYER[y * 8 + x] < (Number(pct[1]) / 100) * 64 : TILE[name] ?? TILE.ltUpDiag
  let d = ''
  for (let y = 0; y < 8; y++) for (let x = 0; x < 8; x++) {
    if (!on(x, y)) continue
    let n = 1
    while (x + n < 8 && on(x + n, y)) n++
    d += `M${x} ${y}h${n}v1h${-n}z`
    x += n
  }
  return d
}
export const PATTERNS: readonly string[] = [...['5', '10', '20', '25', '30', '40', '50', '60', '70', '75', '80', '90'].map((n) => 'pct' + n), ...Object.keys(TILE)]
