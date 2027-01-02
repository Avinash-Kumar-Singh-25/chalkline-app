// The pens: how pressure, tilt and speed become a line, and how each pen looks on the paper.
// A stroke drawn with these is stored as { type: 'stroke', pen, size, color, points: [[x, y, width, dark?], ...] },
// where width is a multiple of size. It is worked out while you write, so changing the pen setup never alters old writing.
import { getStrokeOutlinePoints } from './vendor/perfect-freehand.mjs';

const clamp = (v, a, b) => Math.max(a, Math.min(b, v)), sat = v => clamp(v, 0, 1), mix = (a, b, t) => a + (b - a) * t;
const round2 = v => Math.round(v * 100) / 100;

export const PENS = ['fountain', 'ball', 'pencil'];
// A typical hand. "Fit the pen to my hand" replaces it: the pressures of light, normal and hard writing (0 to 1),
// the normal speed in screen pixels per millisecond, and the normal angle of the pen in degrees (90 is upright).
export const HAND = { light: .12, normal: .32, hard: .7, speed: .7, alt: 50 };

// the pen's own pressure -> how hard that is for this hand (light .2, normal .5, hard .92)
export function press(raw, hand = HAND) {
  const at = [[0, 0], [hand.light, .2], [hand.normal, .5], [hand.hard, .92], [1, 1]];
  for (let i = 1; i < at.length; i++) { const [x0, y0] = at[i - 1], [x1, y1] = at[i]; if (raw <= x1) return x1 > x0 ? mix(y0, y1, (raw - x0) / (x1 - x0)) : y1; }
  return 1;
}
// how upright the pen is, in degrees; 90 when it doesn't say
export function altitude(e) {
  if (typeof e.altitudeAngle === 'number' && e.altitudeAngle > 0) return e.altitudeAngle * 180 / Math.PI;
  const tx = Math.tan((e.tiltX || 0) * Math.PI / 180), ty = Math.tan((e.tiltY || 0) * Math.PI / 180);
  return Math.atan2(1, Math.hypot(tx, ty)) * 180 / Math.PI;
}

/* ============ a pen on the paper: samples in, line out ============ */
export class Nib {
  // real: the device sends pressure. k: screen pixels per page unit
  constructor({ pen, size, hand = HAND, real = false, k = 1 }) { Object.assign(this, { pen, size, hand, real, k, points: [], len: 0, sp: 0, vf: 0, vx: 0, vy: 0, lean: 0, dir: 1 }); }
  copy() { const n = Object.assign(Object.create(Nib.prototype), this); n.points = this.points.length ? [this.points[this.points.length - 1].slice()] : []; return n; }
  add({ x, y, p = .5, alt = 90, t }) {
    const lean = sat((this.hand.alt - 10 - alt) / 25);
    if (this.t === undefined) {
      Object.assign(this, { x, y, rx: x, ry: y, t, lean, p: this.real ? press(p, this.hand) : .5 });
      this.points.push(this.mark(x, y)); return;
    }
    const dt = clamp(t - this.t || 2, 1, 120); this.t = Math.max(t, this.t);
    const ease = tau => 1 - Math.exp(-dt / tau), dx = (x - this.rx) * this.k, dy = (y - this.ry) * this.k, d = Math.hypot(dx, dy);
    this.rx = x; this.ry = y;
    this.sp += (d / dt - this.sp) * ease(40); this.vf += (d / dt - this.vf) * ease(12);
    this.vx += (dx / dt - this.vx) * ease(10); this.vy += (dy / dt - this.vy) * ease(10);
    // steady when slow, nothing held back when fast, so small letters keep their corners
    const a = ease(1000 / (2 * Math.PI * (14 + 120 * this.vf)));
    const ox = this.x, oy = this.y; this.x += (x - ox) * a; this.y += (y - oy) * a;
    this.p += ((this.real ? press(p, this.hand) : .74 - .42 * sat(this.sp / this.hand.speed / 3)) - this.p) * ease(this.real ? 14 : 30);
    this.lean += (lean - this.lean) * ease(60);
    const mx = this.x - ox, my = this.y - oy, m = Math.hypot(mx, my);
    if (m * this.k > .25) this.dir += (1 + .13 * Math.sin(2 * (Math.atan2(my, mx) - .1)) - this.dir) * ease(28);      // a nib is a little wider across than along
    this.len += m;
    const last = this.points[this.points.length - 1], q = this.mark(this.x, this.y);
    if (Math.hypot(q[0] - last[0], q[1] - last[1]) * this.k < .7) { for (let i = 2; i < q.length; i++) last[i] = Math.max(last[i], q[i]); }   // resting: the ink gathers
    else this.points.push(q);
  }
  // width and darkness where the pen is now
  mark(x, y) {
    const { p, lean } = this, fast = sat(this.sp / this.hand.speed / 2.5); let w, d;
    if (this.pen === 'ball') { w = .46 + .2 * p; d = .74 + .36 * p - .08 * fast; }
    else if (this.pen === 'pencil') { w = .46 + .36 * p + 2.1 * lean; d = .22 + .78 * p - .3 * lean - .08 * fast; }
    else {
      w = (.3 + 1.3 * p) * (1.14 - .28 * fast) * this.dir * (1 + .5 * lean);
      if (!this.real) w *= mix(.55, 1, sat(this.len / (this.size * 1.2)));
    }
    const q = [round2(x), round2(y), round2(w)]; if (d !== undefined) q.push(round2(sat(d))); return q;
  }
  // the line with a short guess of where the pen is going; the guess is shown but never kept
  ahead(samples) {
    if (!samples.length || this.t === undefined) return this.points;
    const n = this.copy(); for (const s of samples) n.add({ p: s.p, alt: s.alt, x: s.x, y: s.y, t: s.t });
    n.reach(); return this.points.slice(0, -1).concat(n.points);
  }
  guess(ms) { return [{ x: this.rx + this.vx * ms / this.k, y: this.ry + this.vy * ms / this.k, t: this.t + ms, p: this.rawP, alt: this.rawAlt }]; }
  // carry the line the last bit, to exactly where the pen is
  reach() {
    const last = this.points[this.points.length - 1];
    if (Math.hypot(this.rx - last[0], this.ry - last[1]) * this.k > .5) this.points.push([round2(this.rx), round2(this.ry), ...last.slice(2)]);
  }
  // the pen leaves the paper: a quick flick ends in a point, a slow stop ends full
  lift(t) {
    const quick = this.sp / this.hand.speed; this.reach();
    const P = this.points; if (P.length < 3 || this.pen === 'ball' || (t !== undefined && t - this.t > 60)) return P;
    const L = Math.min(this.sp * (this.real ? 16 : 30) / this.k, this.len * .4, this.size * 8); if (quick < .5 || L < 2) return P;
    let run = 0;
    for (let i = P.length - 1; i >= 0 && run < L; i--) {
      const f = mix(this.real ? .35 : .18, 1, Math.pow(run / L, .7)); P[i][2] = round2(P[i][2] * f); if (P[i].length > 3) P[i][3] = round2(P[i][3] * mix(f, 1, .5));
      if (i) run += Math.hypot(P[i][0] - P[i - 1][0], P[i][1] - P[i - 1][1]);
    }
    return P;
  }
}

/* ============ the shape of a line ============ */
export const widest = s => s.points.reduce((m, p) => Math.max(m, p[2]), 0);
function thin(pts, gap) {      // points very close together only add noise to the edges
  const out = [pts[0]];
  for (let i = 1; i < pts.length - 1; i++) { const a = out[out.length - 1]; if (Math.hypot(pts[i][0] - a[0], pts[i][1] - a[1]) >= gap) out.push(pts[i]); }
  if (pts.length > 1) { const z = pts[pts.length - 1], a = out[out.length - 1]; if (out.length > 1 && Math.hypot(z[0] - a[0], z[1] - a[1]) < gap) out.pop(); out.push(z); }
  return out;
}
export function edge(pts, size, k = 1) {      // the outline of a line with a width at every point, or null for a dot
  const P = thin(pts, Math.max(.8, size * .1)); let run = 0;
  const S = P.map((p, i) => {
    const a = P[i - 1], d = a ? Math.hypot(a[0] - p[0], a[1] - p[1]) : 0; run += d;
    return { point: [p[0], p[1]], pressure: p[2] * k / 2, vector: d ? [(a[0] - p[0]) / d, (a[1] - p[1]) / d] : [1, 1], distance: d, runningLength: run };
  });
  if (run < 3.2 || S.length < 2) return null;
  S[0].vector = S[1].vector;
  return getStrokeOutlinePoints(S, { size, thinning: 1, smoothing: .1, simulatePressure: false, last: true });
}
function shape(pts, size, k = 1) {
  const path = new Path2D(), o = edge(pts, size, k);
  if (!o || o.length < 4) { for (const p of pts) { const r = Math.max(.4, size * p[2] * k / 2); path.moveTo(p[0] + r, p[1]); path.arc(p[0], p[1], r, 0, 7); } return path; }
  const n = o.length, mid = (a, b) => [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2], m0 = mid(o[n - 1], o[0]); path.moveTo(m0[0], m0[1]);
  for (let i = 0; i < n; i++) { const m = mid(o[i], o[(i + 1) % n]); path.quadraticCurveTo(o[i][0], o[i][1], m[0], m[1]); }
  path.closePath(); return path;
}
// what to fill: one shape for the fountain pen; for pencil and ballpoint a shape for each stretch of equal darkness
const TOP = 8;
export function inkOf(s) {
  const pts = s.points; if (s.pen === 'fountain' || pts[0].length < 4) return [{ path: shape(pts, s.size), level: TOP }];
  const out = [], pencil = s.pen === 'pencil'; let at = 0, level = Math.round(pts[0][3] * TOP);
  const flush = end => {
    const part = pts.slice(at, end + 1);
    if (pencil) { const lv = Math.min(level, TOP - 1); out.push({ path: shape(part, s.size), level: Math.max(0, lv - 2) }, { path: shape(part, s.size, .62), level: lv }); }
    else out.push({ path: shape(part, s.size), level });
  };
  for (let i = 1; i < pts.length; i++) if (Math.abs(pts[i][3] * TOP - level) > .7) { flush(i); at = i; level = Math.round(pts[i][3] * TOP); }
  flush(pts.length - 1); return out;
}
export function drawInk(ctx, s, ink = inkOf(s)) {
  for (const f of ink) { ctx.fillStyle = f.level >= TOP ? s.color : tooth(ctx, s.color, f.level, s.pen === 'pencil' ? .88 : 1); ctx.fill(f.path); }
}

/* ============ the paper's tooth ============ */
// One small sheet of bumps that repeats without a seam. A pencil touches only the bumps, and more of them the harder you press.
const N = 512, PER = 2;      // N dots across, PER dots to a page unit
export const TILE = N / PER;
let bumps = null;
function relief() {
  if (bumps) return bumps;
  let seed = 20261; const rnd = () => ((seed = Math.imul(seed ^ seed >>> 15, 2246822519) + 1013904223 | 0) >>> 0) / 4294967296;
  const sum = new Float32Array(N * N);
  for (const [r, amount] of [[1, 1], [2, .4]]) {
    let a = Float32Array.from({ length: N * N }, rnd);
    for (let pass = 0; pass < 2; pass++) for (const [step, line] of [[1, N], [N, 1]]) {
      const b = new Float32Array(N * N);
      for (let j = 0; j < N; j++) for (let i = 0; i < N; i++) { let v = 0; for (let q = -r; q <= r; q++) v += a[j * line + ((i + q + N) % N) * step]; b[j * line + i * step] = v; }
      a = b;
    }
    let m = 0, sd = 0; for (const v of a) m += v; m /= a.length; for (const v of a) sd += (v - m) ** 2; sd = Math.sqrt(sd / a.length);
    for (let i = 0; i < a.length; i++) sum[i] += (a[i] - m) / sd * amount;
  }
  // spread evenly from 0 to 1, so "touch 40% of the bumps" is exactly that
  const order = Uint32Array.from(sum, (_, i) => i).sort((a, b) => sum[a] - sum[b]); bumps = new Float32Array(N * N);
  order.forEach((at, i) => { bumps[at] = i / (N * N - 1); });
  return bumps;
}
const tiles = new Map();
function tile(ctx, key, rgb, alpha) {
  let p = tiles.get(key); if (p) { tiles.delete(key); tiles.set(key, p); return p; }      // most recently used last
  const c = document.createElement('canvas'); c.width = c.height = N; const x = c.getContext('2d'), im = x.createImageData(N, N), b = relief();
  for (let i = 0; i < b.length; i++) { im.data[i * 4] = rgb[0]; im.data[i * 4 + 1] = rgb[1]; im.data[i * 4 + 2] = rgb[2]; im.data[i * 4 + 3] = 255 * alpha(b[i]); }
  x.putImageData(im, 0, 0); p = ctx.createPattern(c, 'repeat'); p.setTransform(new DOMMatrix().scale(1 / PER)); tiles.set(key, p);
  if (tiles.size > 32) tiles.delete(tiles.keys().next().value);
  return p;
}
const COVER = [.14, .26, .38, .5, .62, .74, .86, .96];
const rgbOf = hex => [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16));
function tooth(ctx, color, level, strength) {
  const from = 1 - COVER[level], low = strength === 1 ? .78 : .5 * COVER[level];      // even the hollows take a little
  return tile(ctx, color + level + strength, rgbOf(color), h => mix(low, 1, sat((h - from) / .3 + .5)) * strength);
}
// the same bumps, seen very faintly on the empty page; "down" keeps them running on from the page above
export function drawGrain(ctx, W, H, dark, down = 0) {
  const y = down % TILE; ctx.save(); ctx.translate(0, -y);
  ctx.fillStyle = dark ? tile(ctx, 'dark', [255, 255, 255], h => .05 * h * h) : tile(ctx, 'light', [96, 84, 62], h => .055 * (1 - h) ** 2);
  ctx.fillRect(0, y, W, H); ctx.restore();
}

/* ============ fitting the pen to a hand ============ */
const median = v => { const s = v.slice().sort((a, b) => a - b); return s.length ? s[s.length >> 1] : undefined; };
// strokes: { light, normal, hard }, each a list of strokes, each a list of { x, y, p, alt, t } in screen pixels
export function fitHand(strokes, real) {
  const mid = s => s.slice(Math.floor(s.length * .2), Math.max(1, Math.ceil(s.length * .8)));      // not the touch-down or the lift
  const speeds = []; for (const s of strokes.normal) for (let i = 4; i < s.length; i += 4) { const a = s[i - 4], b = s[i], dt = b.t - a.t, d = Math.hypot(b.x - a.x, b.y - a.y); if (dt > 0 && d > 1) speeds.push(d / dt); }
  const hand = { ...HAND, speed: clamp(median(speeds) || HAND.speed, .15, 2.5) }; if (!real) return hand;
  const [light, normal, hard] = ['light', 'normal', 'hard'].map(k => median(strokes[k].flatMap(s => mid(s).map(q => q.p))));
  if (!(hard - light > .08) || normal < light - .05 || normal > hard + .05) return null;       // the three came out too alike to tell apart
  const step = (hard - light) * .2, n = clamp(normal, light + step, hard - step);
  Object.assign(hand, { light: round2(clamp(light, .01, .9)), normal: round2(clamp(n, .03, .94)), hard: round2(clamp(hard, .06, .97)) });
  const alt = median(strokes.normal.flatMap(s => s.map(q => q.alt))); if (alt < 88) hand.alt = Math.round(clamp(alt, 25, 75));
  return hand;
}
