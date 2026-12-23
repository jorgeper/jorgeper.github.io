// Endless rally road. The road is generated a piece at a time (straights and corners built from
// curvature ramps, the way real roads are surveyed), then baked to one sample per metre.
//
// Conventions used everywhere: +Y up, heading 0 looks along +Z, positive curvature turns LEFT,
// and `lat` is the signed distance from the centre line, positive to the LEFT.
import { clamp, lerp, noise1, noise2, rng, sat, smoothstep, hash2 } from '../core/util.js';

const CELL = 16;
// Corner radius for pace-note grades 1 (hairpin) .. 6 (flat out)
const RADIUS = [0, 15, 24, 37, 56, 90, 160];
export const MAX_INFLUENCE = 52; // metres from the centre line in which the road shapes the land

export class Road {
  /** opts: puddles, bumps, jumps, mud (0 none, 1 normal, 2 and up a lot; without jumps they follow the bumps), wet and snow (0 or 1). Same seed, same route, whatever the options. */
  constructor(seed, natural, axisX, opts = {}, tour = null) {
    this.seed = seed; this.tour = tour; this._pw = new Float32Array(4);
    this.o = { puddles: 1, bumps: 1, mud: 1, wet: 0, snow: 0, ...opts };
    this.natural = natural;
    this.axisX = axisX;
    this.rand = rng(seed);
    this.frand = rng(seed * 7 + 3);   // features draw from their own numbers, so the options never move the road
    this.base = 0;            // s of pts[0]
    this.pts = [];            // finished samples, one per metre
    this.raw = [];            // laid-out samples waiting for their height
    this.rawBase = 0;
    this.corners = [];        // pace notes {s, dir, grade, angle, ...}
    this.features = [];       // crests, jumps, dips along the road
    this.puddles = [];
    this.cells = new Map();
    this.x = axisX(0); this.z = 0; this.th = 0; this.s = 0;
    this.prevDir = 1;
    this.nextFeature = 170;
    this.nextFord = 300;
    this.jrand = rng(seed * 13 + 5); this.scan = 150; this.nextJump = 190; this.easy = this.fast = 0;
    this.nextSoft = 230;              // the next mud bath or run of bumps
    this._layStraight(150);
  }

  get end() { return this.base + this.pts.length - 1; }

  // ---- Layout ------------------------------------------------------------------------------
  _step(k, extra) {
    this.raw.push({ x: this.x, z: this.z, th: this.th, k, wide: extra || 0, hn: this.natural(this.x, this.z) });
    const mid = this.th + k * 0.5;
    this.x += Math.sin(mid); this.z += Math.cos(mid);
    this.th += k; this.s += 1;
  }

  _layStraight(len) {
    const start = this.s;
    // Straights are never quite straight.
    const amp = 0.0012 * this.rand.range(-1, 1);
    for (let i = 0; i < len; i++) this._step(amp * Math.sin((i / len) * Math.PI * 2));
    this._features(start, len, true);
  }

  _layCorner(grade, dir, angle, mod) {
    const R = RADIUS[grade] * this.rand.range(0.9, 1.12);
    const ramp = clamp(R * 0.55, 9, 42);
    let hold = Math.max(4, angle * R - ramp);
    const start = this.s;
    const kp = dir / R;
    const wide = grade <= 2 ? 1.3 : 0;
    const total = ramp * 2 + hold;
    // "tightens" squeezes the exit, "opens" relaxes it
    for (let i = 0; i < total; i++) {
      let f = i < ramp ? i / ramp : i > ramp + hold ? (total - i) / ramp : 1;
      f = f * f * (3 - 2 * f);
      const u = i / total;
      const m = mod === 'tightens' ? lerp(0.72, 1.28, smoothstep(0.3, 0.75, u)) : mod === 'opens' ? lerp(1.22, 0.75, smoothstep(0.3, 0.75, u)) : 1;
      this._step(kp * f * m, wide * f);
    }
    this.corners.push({ s: start + ramp * 0.35, end: start + total - ramp * 0.35, dir, grade, angle, mod: mod || '', long: angle > 1.35 && grade > 2 && grade < 6 });
    this.prevDir = dir;
  }

  _features(start, len, straight) {
    const r = this.frand, { puddles: P, bumps: B, jumps: J, mud: M } = this.o;
    if (len < 34) return;
    // Mud baths and runs of bumps fit in shorter gaps, and between the bigger things.
    const soft = () => {
      if (start + len < this.nextSoft) return;
      const s = start + len * r.range(0.4, 0.6), pick = r(), far = r.range(150, 420);
      const mud = pick * (M + B) < M;
      if ((mud ? M : B) < 0.15) return;
      if (this.features.some((f) => Math.abs(f.s - s) < 48)) return;
      if (mud) this.features.push({ type: 'mud', s, amp: -0.16, w: Math.min(len * 0.42, r.range(12, 22)) });
      else this.features.push({ type: 'bumps', s, amp: r.range(0.15, 0.24) * lerp(0.7, 1.15, sat(B - 0.5)), w: Math.min(len * 0.4, r.range(15, 24)), l: r.range(6.4, 8.2) });
      this.nextSoft = s + far / Math.max(0.5, Math.max(M, B));
    };
    if (start + len < this.nextFeature || len < 55) { soft(); return; }
    const s = start + len * r.range(0.42, 0.62);
    if (s > this.nextFord && len > 60 && P > 0.1) {
      // Either a deep dip, or a long flat stretch that has gone under water.
      const L = Math.min(len * 0.36, r.range(15, 34)), long = r() < 0.35 + 0.25 * P && L > 14;
      this.features.push(long ? { type: 'ford', s, amp: -0.27, w: 9, L } : { type: 'ford', s, amp: -0.55, w: 9 });
      this.nextFord = s + r.range(480, 1100) / Math.max(0.45, P);
      this.nextFeature = s + r.range(110, 220);
      return;
    }
    const big = Math.sqrt(Math.max(B, 0.12));
    if (len > 90 && r() < 0.66 && B > 0.1 && J === undefined) {
      this.features.push({ type: 'jump', s, amp: r.range(0.75, 1.25) * lerp(0.7, 1.22, sat(B / 2)), w: r.range(6.5, 8.5) });
      this.nextFeature = s + r.range(190, 430) / big;
    } else {
      this.features.push({ type: 'crest', s, amp: r.range(0.5, 1.0) * Math.min(1.15, big) * (J < 0.08 ? 0.4 : 1), w: r.range(10, 15) * (J < 0.08 ? 1.5 : 1) });
      this.nextFeature = s + r.range(110, 260) / big;
    }
    if (len > 130) soft();
  }

  /** Jumps by the slider: it walks along the finished route and builds one wherever the road runs easily enough for take-off and landing. */
  _jumps() {
    const J = this.o.jumps, end = this.s - 86; if (J === undefined || J < 0.08) return;
    const r = this.jrand, most = sat((J - 1) / 1.2), bend = 1 / lerp(260, 160, most), k = (s) => Math.abs(this.raw[s - this.rawBase].k);
    for (; this.scan < end; this.scan++) {
      const s = this.scan, q = k(s); this.easy = q > bend ? 0 : this.easy + 1; this.fast = q > 0.022 ? 0 : this.fast + 1;
      if (s < this.nextJump || this.easy < 24 || this.fast < 45) continue;
      let ok = true; for (let u = 1; u < 84 && ok; u += 2) ok = k(s + u) < (u < 50 ? bend : 0.019);
      if (!ok || this.features.some((f) => (f.type === 'ford' ? Math.abs(f.s - s) < 42 + (f.L || 0) : f.type === 'mud' ? Math.abs(f.s - s) < 14 + f.w : f.s > s - 44 && f.s <= s - 22))) continue;
      this.features = this.features.filter((f) => f.type === 'ford' || f.type === 'mud' || Math.abs(f.s - s) > 44);   // a jump takes the place of the smaller humps round it
      this.features.push({ type: 'jump', s, amp: r.range(0.78, 1.22) * lerp(0.85, 1.36, sat(J / 2)), w: r.range(6.6, 8) * lerp(1, 0.68, sat(J / 2.2)) }); this.nextJump = s + Math.max(46, r.range(0.65, 1.35) * 330 / J ** (J < 1 ? 1.2 : 2));
    }
  }

  _layPiece() {
    const r = this.rand;
    // How twisty this part of the stage is, changing slowly.
    const twist = 0.5 + 0.5 * noise1(this.s / 900 + this.seed * 0.13);
    const p = r();
    let straight;
    if (p < 0.34 + 0.2 * twist) straight = 0;
    else if (p < 0.8) straight = r.range(14, 70);
    else straight = r.range(80, 190);
    // No long runs up the valley side: there the road turns back instead.
    const side = this.x - this.axisX(this.z);
    if (Math.abs(side) > 80 && side * Math.sin(this.th) > 0) straight = Math.min(straight, 12);
    if (straight) this._layStraight(Math.round(straight));

    const g = r();
    const e = 0.75 + 0.5 * twist;
    let grade = g < 0.055 * e ? 1 : g < 0.13 * e ? 2 : g < 0.34 * e ? 3 : g < 0.6 ? 4 : g < 0.83 ? 5 : 6;
    const deg = Math.PI / 180;
    let angle = [0, r.range(125, 165), r.range(60, 105), r.range(40, 100), r.range(30, 82), r.range(22, 62), r.range(14, 42)][grade] * deg;
    // Ease the driver in at the very start.
    if (this.s < 380 && grade < 4) { grade = 4; angle = r.range(30, 50) * deg; }

    // Keep the road heading broadly along the valley, and near its axis.
    const off = this.x - this.axisX(this.z);
    const LIM = 86 * deg;
    let dir = r() < 0.7 ? -this.prevDir : this.prevDir;
    const drift = off + Math.sin(this.th) * 60;
    if (Math.abs(drift) > 70 && r() < 0.75 + (Math.abs(drift) - 70) / 120) dir = drift > 0 ? -1 : 1;
    let end = this.th + dir * angle;
    if (Math.abs(end) > LIM) { dir = -dir; end = this.th + dir * angle; }
    if (Math.abs(end) > LIM) {
      dir = this.th > 0 ? -1 : 1;
      angle = Math.min(angle, LIM + Math.abs(this.th));
    }
    if (angle < 0.2) return;
    const mod = grade >= 3 && grade <= 5 && angle > 0.7 ? (r() < 0.2 ? 'tightens' : r() < 0.16 ? 'opens' : '') : '';
    this._layCorner(grade, dir, angle, mod);
  }

  // ---- Height and surface ------------------------------------------------------------------
  _bake(count) {
    const LOOK = 90, AIM = 24, MAXG = 0.145;
    const raw = this.raw;
    for (let n = 0; n < count; n++) {
      const s = this.base + this.pts.length;
      const i = s - this.rawBase;
      // Smooth the lie of the land under the road: that is what a road builder does.
      let sum = 0, w = 0;
      for (let u = -LOOK; u <= LOOK; u += 6) {
        const q = raw[clamp(i + AIM + u, 0, raw.length - 1)];
        const g = Math.exp(-(u * u) / (2 * 34 * 34));
        sum += q.hn * g; w += g;
      }
      // Follow it like a survey crew: never steeper than about one in seven, and never a sudden change of grade.
      const aim = sum / w;
      if (this.ry === undefined) { this.ry = aim; this.rg = 0; }
      const want = clamp((aim - this.ry) / AIM, -MAXG, MAXG);
      const level = this.features.some((f) => f.L && s > f.s - f.L - 22 && s < f.s + f.L + 2);        // water lies flat, so the road under it does too
      this.rg += level ? clamp(-this.rg, -0.011, 0.011) : clamp(want - this.rg, -0.006, 0.006); this.ry += this.rg;
      let y = this.ry;
      for (const f of this.features) {
        const d = s - f.s;
        if (d < -70 || d > 70) continue;
        if (f.type === 'jump') {
          // Gentle ramp up, sharper lip, quick fall-away.
          const up = Math.exp(-(d * d) / (2 * (f.w * 1.9) ** 2)), dn = Math.exp(-(d * d) / (2 * f.w ** 2));
          y += f.amp * (d < 0 ? up : dn);
        } else if (f.type === 'bumps') {
          // A run of rollers, fading in and out so the first one never kicks.
          if (Math.abs(d) < f.w) y += f.amp * 0.5 * (1 - Math.cos((d / f.l) * Math.PI * 2)) * smoothstep(f.w, f.w * 0.55, Math.abs(d));
        } else if (f.L) y += f.amp * smoothstep(f.L + 5, f.L - 7, Math.abs(d));
        else if (f.type === 'mud') y += f.amp * smoothstep(f.w + 4, f.w - 4, Math.abs(d));
        else y += f.amp * Math.exp(-(d * d) / (2 * f.w * f.w));
      }
      // Gentle long-wave undulation keeps the suspension working.
      const bump = Math.min(this.o.bumps, 1.7);
      y += ((0.05 + 0.13 * bump) * noise1(s / 13 + 91) + (0.02 + 0.065 * bump) * noise1(s / 5.3 + 7)) * (level ? 0.3 : 1);
      const r = raw[i];
      let mud = this.o.mud < 0.05 ? 0 : smoothstep(-0.12, 0.3, noise1(s / 330 + this.seed * 0.7) + 0.22 * noise1(s / 60) + (this.o.mud - 1) * 0.42 + this.o.wet * 0.12), ford = 0, bath = 0;
      for (const f of this.features) {
        if (f.type === 'ford') { if (!f.L && Math.abs(f.s - s) < 22) ford = 1; } else if (f.type === 'mud') bath = Math.max(bath, smoothstep(f.w + 3, f.w - 5, Math.abs(f.s - s)));
      }
      mud = Math.max(mud, bath);
      const W = this.tour ? this.tour.at(r.x, r.z, this._pw) : [1, 0, 0, 0], ps = W[2], ds = W[3], sn = Math.max(this.o.snow * (1 - smoothstep(0.18, 0.5, ds)), smoothstep(0.35, 0.7, ps));
      mud = Math.max(mud, ford * (this.o.mud < 0.05 ? 0.4 : 1)) * (1 - ds) * (1 - 0.45 * ps);
      // In the desert drifts of soft sand lie across the road instead: kept as minus mud.
      if (ds > 0) mud -= ds * smoothstep(-0.18, 0.5, noise1(s / 47 + this.seed * 0.31) + 0.35 * noise1(s / 13 + 4) + (this.o.mud - 1) * 0.3);
      // On the pass a rock wall rises on one side and the ground drops away on the other.
      const face = noise1(s / 210 + this.seed * 0.9), wall = ps * smoothstep(0.03, 0.2, Math.abs(face)), up = wall * (7 + 8 * Math.abs(noise1(s / 60 + 20))), down = -wall * (5 + 9 * Math.abs(noise1(s / 90 + 33)));
      this.pts.push({
        x: r.x, y, z: r.z, th: r.th, k: r.k,
        hw: 3.95 + 0.5 * noise1(s / 95 + 3) + r.wide,
        bank: clamp(r.k * 2.6, -0.075, 0.075),
        mud, bath: bath * (1 - ds), sn, ds, ps,
        bl: (2.6 - 1.5 * ds) * noise1(s / 75 + 40) + 0.9 * noise1(s / 23 + 11) + (face > 0 ? up : down),
        br: (2.6 - 1.5 * ds) * noise1(s / 82 + 80) + 0.9 * noise1(s / 21 + 55) + (face > 0 ? down : up),
        hn: r.hn,
      });
      const pt = this.pts[this.pts.length - 1];
      if (s % 3 === 0) {
        const key = Math.floor(pt.x / CELL) + ',' + Math.floor(pt.z / CELL);
        let c = this.cells.get(key);
        if (!c) this.cells.set(key, (c = []));
        c.push(s);
      }
      if (s > 40) this._puddlesAt(s - 12);
    }
  }

  _puddlesAt(s) {
    // Fords first: one wide sheet of water across the road.
    for (const f of this.features) {
      if (f.type === 'ford' && Math.floor(f.s) === s) { if (f.L) this._addPuddle(s, 0, f.L + 2, 6.5, 0.035, true, 1); else this._addPuddle(s, 0, 7.5, 6.5, 0.2, true); }
      else if (f.L && Math.abs(f.s - s) < f.L + 8) return;
    }
    if (s % 5 && !(s % 3 === 0 && this.pt(s).bath > 0.6)) return;
    const p = this.pt(s), P = this.o.puddles * (1 + 0.35 * this.o.wet) * (1 - 0.88 * p.ds);
    const slope = Math.abs(this.pt(s + 3).y - this.pt(s - 3).y) / 6;
    const h = hash2(s, this.seed, 3);
    const chance = Math.max(P * (0.055 + 0.5 * smoothstep(0.35, 0.9, p.mud)), Math.min(1, P * 2) * 0.75 * smoothstep(0.5, 0.9, p.bath));
    if (h > chance || slope > 0.055) return;
    // Now and then the whole road is under water: nothing for it but to go through.
    if (hash2(s, this.seed, 8) < 0.10 * Math.min(P, 2.2) && slope < 0.03 && s > 130 && Math.abs(p.k) < 0.02) {
      const a = lerp(2.6, 4.6, hash2(s, this.seed, 9)), b = p.hw - 0.35;
      if (!this.puddles.some((q) => Math.abs(q.s - s) < q.rs + a + 1.5)) { this._addPuddle(s, 0, a, b, lerp(0.09, 0.15, hash2(s, this.seed, 10)), false); return; }
    }
    const side = hash2(s, this.seed, 4);
    const lat = side < 0.4 ? 1.0 : side < 0.8 ? -1.0 : (side - 0.9) * 40 * 0.6; // mostly in the wheel ruts
    const big = lerp(0.85, 1.25, sat(P / 2)), rx = lerp(1.3, 3.6, hash2(s, this.seed, 5)) * big, ry = lerp(0.55, 1.35, hash2(s, this.seed, 6)) * big;
    if (this.puddles.some((q) => Math.abs(q.s - s) < q.rs + rx + 0.6 && Math.abs(q.lat - lat) < q.rl + ry)) return;
    this._addPuddle(s, lat, rx, ry, lerp(0.05, 0.11, hash2(s, this.seed, 7)), false);
  }

  _addPuddle(s, lat, rs, rl, depth, ford, long = 0) {
    let level = Infinity;
    for (let a = 0; a < 8; a++) {
      const c = Math.cos((a * Math.PI) / 4), q = Math.sin((a * Math.PI) / 4);
      const ss = s + c * rs, pl = lat + q * rl;
      if (Math.abs(pl) > 4.2) continue;
      level = Math.min(level, this.pt(ss).y + this.pt(ss).bank * pl);
    }
    this.puddles.push({ s, lat, rs, rl, depth: depth + 0.03, level: level - 0.012, ford, long });
  }

  ensure(sAhead) {
    while (this.s < sAhead + 260) { this._layPiece(); this._jumps(); }
    const need = Math.min(sAhead, this.s - 140) - this.end;
    if (need > 0) this._bake(need);
  }

  trim(sBehind) {
    const n = Math.floor(sBehind) - this.base;       // whole metres only: pts is indexed by them
    if (n < 200) return;
    for (const [key, list] of this.cells) {
      const keep = list.filter((s) => s >= sBehind);
      if (keep.length) this.cells.set(key, keep); else this.cells.delete(key);
    }
    this.pts.splice(0, n); this.base += n;
    const rn = this.base - 120 - this.rawBase;
    if (rn > 0) { this.raw.splice(0, rn); this.rawBase += rn; }
    this.features = this.features.filter((f) => f.s > sBehind - 80);
    this.corners = this.corners.filter((c) => c.end > sBehind);
    this.puddles = this.puddles.filter((p) => p.s > sBehind);
  }

  // ---- Queries -----------------------------------------------------------------------------
  pt(s) { return this.pts[clamp(Math.round(s) - this.base, 0, this.pts.length - 1)]; }

  sample(s, out = {}) {
    const f = clamp(s - this.base, 0, this.pts.length - 1.001);
    const i = f | 0, t = f - i, a = this.pts[i], b = this.pts[i + 1];
    out.s = s;
    // Hermite keeps the centre line smooth between one-metre samples.
    const t2 = t * t, t3 = t2 * t, h1 = 2 * t3 - 3 * t2 + 1, h2 = t3 - 2 * t2 + t, h3 = 1 - h1, h4 = t3 - t2;
    out.x = h1 * a.x + h2 * Math.sin(a.th) + h3 * b.x + h4 * Math.sin(b.th);
    out.z = h1 * a.z + h2 * Math.cos(a.th) + h3 * b.z + h4 * Math.cos(b.th);
    const p = this.pts[i - 1] || a, q = this.pts[i + 2] || b;
    out.y = h1 * a.y + h2 * (b.y - p.y) * 0.5 + h3 * b.y + h4 * (q.y - a.y) * 0.5;
    out.th = a.th + (b.th - a.th) * t;
    out.k = lerp(a.k, b.k, t);
    out.hw = lerp(a.hw, b.hw, t); out.bank = lerp(a.bank, b.bank, t); out.mud = lerp(a.mud, b.mud, t);
    out.bl = lerp(a.bl, b.bl, t); out.br = lerp(a.br, b.br, t); out.sn = lerp(a.sn, b.sn, t); out.ds = lerp(a.ds, b.ds, t); out.ps = lerp(a.ps, b.ps, t);
    return out;
  }

  /** Nearest point on the road. Returns null when further than MAX_INFLUENCE. */
  project(x, z, out = {}) {
    const cx = Math.floor(x / CELL), cz = Math.floor(z / CELL);
    let best = 1e9, bs = -1;
    let wy = 0, ww = 0;
    const R = MAX_INFLUENCE, R2 = R * R, n = Math.ceil(R / CELL);
    for (let i = -n; i <= n; i++) for (let j = -n; j <= n; j++) {
      const c = this.cells.get((cx + i) + ',' + (cz + j));
      if (!c) continue;
      for (const s of c) {
        const p = this.pts[s - this.base];
        if (!p) continue;
        const dx = x - p.x, dz = z - p.z, d2 = dx * dx + dz * dz;
        if (d2 < best) { best = d2; bs = s; }
        if (d2 < R2) { const q = 1 - d2 / R2, w = (q * q) / (d2 + 9); wy += w * p.y; ww += w; }
      }
    }
    if (bs < 0 || ww <= 1e-9) return null;
    this._refine(x, z, bs, out);
    out.avgY = wy / ww;
    return out;
  }

  /** Is some other stretch of road clearly closer than the one at `cur`? Finds the car again after it has cut
   *  across a bend, where walking along the road from the old position would get stuck on the wrong leg. */
  relocate(x, z, cur, dist) {
    const p = this.project(x, z, this._rl || (this._rl = {}));
    return p && p.dist < dist - 2.5 && Math.abs(p.s - cur) > 6 ? p : null;
  }

  /** Fast version when the approximate position along the road is known. */
  projectNear(x, z, hint, out = {}) {
    let bs = Math.round(clamp(hint, this.base + 1, this.end - 1)), best = 1e18;
    for (let step = 8; step >= 1; step >>= 1) {
      let moved = true, guard = 0;
      while (moved && guard++ < 60) {
        moved = false;
        for (const s of [bs - step, bs + step, bs]) {
          const p = this.pts[s - this.base];
          if (!p) continue;
          const d = (x - p.x) ** 2 + (z - p.z) ** 2;
          if (d < best - 1e-9) { best = d; bs = s; moved = true; }
        }
      }
    }
    this._refine(x, z, bs, out);
    out.avgY = undefined;
    return out;
  }

  _refine(x, z, bs, out) {
    let s = bs;
    for (let it = 0; it < 4; it++) {
      const i = clamp(Math.round(s) - this.base, 0, this.pts.length - 1), p = this.pts[i];
      const along = (x - p.x) * Math.sin(p.th) + (z - p.z) * Math.cos(p.th);
      const lat = (x - p.x) * Math.cos(p.th) - (z - p.z) * Math.sin(p.th);
      const ns = this.base + i + clamp(along / Math.max(0.25, 1 - p.k * lat), -1.5, 1.5);
      if (Math.abs(ns - s) < 0.01) { s = ns; break; }
      s = ns;
    }
    this.sample(s, out);
    out.lat = (x - out.x) * Math.cos(out.th) - (z - out.z) * Math.sin(out.th);
    out.dist = Math.hypot(x - out.x, z - out.z);
  }

  /** Height of the drivable ribbon (road, ditch and start of the verge) in road space. */
  profile(r, lat, detail) {
    const a = Math.abs(lat), hw = r.hw;
    // Banking fades out on the verge so it never digs into the hillside.
    let y = r.y + r.bank * clamp(lat, -hw - 1, hw + 1);
    y -= 0.018 * Math.min(a, hw) ** 1.5 * 0.5;                    // crown
    const rut = Math.exp(-(((a - 0.95) / 0.34) ** 2));
    y -= rut * (0.02 + 0.05 * Math.abs(r.mud));                              // wheel ruts
    if (r.sn > 0) y += r.sn * 0.36 * Math.exp(-(((a - hw - 1.55) / 0.85) ** 2)) * (0.8 + 0.25 * noise1(r.s / 6 + (lat > 0 ? 9 : 70)));   // ploughed bank
    if (r.sn < 1) y -= (1 - r.sn) * (0.3 - 0.42 * r.ds) * Math.exp(-(((a - hw - 1.25) / 0.62) ** 2));     // ditch, or in the desert a low bank of sand
    if (detail) {
      const s = r.s;
      const rough = (0.6 + 0.6 * Math.max(0, r.mud)) * (0.35 + 0.65 * Math.min(this.o.bumps, 1.8)) * (1 - 0.3 * r.sn);
      y += rough * (0.012 * noise2(s * 0.95, lat * 1.4) + 0.006 * noise2(s * 2.7, lat * 3.1 + 9));
    }
    return y;
  }

  puddleAt(s, lat, ground, edge = 0) {
    // Returns the ground height after puddle hollows, plus the water depth above it.
    let g = ground, water = -1e9;
    for (const p of this.puddles) {
      let ds = (s - p.s) / p.rs; if (p.long) ds = Math.sign(ds) * Math.max(0, Math.abs(s - p.s) - p.rs + 7) / 7;        // straight sides, round ends
      if (ds > 1.35 || ds < -1.35) continue;
      const dl = (lat - p.lat) / p.rl;
      const r2 = ds * ds + dl * dl;
      if (r2 > 1.8) continue;
      g -= p.depth * Math.max(0, 1 - r2 * 0.62) ** 1.5 * 1.25;
      // Banks: the ground climbs through the water line before the pool runs out.
      const wob = 0.22 * noise1(s * 0.9 + p.s) + 0.12 * noise1(s * 2.7 + lat * 0.6), rim = Math.max(smoothstep(0.95, 1.65, r2 + wob), smoothstep(-0.1, 1.35, edge + wob * 1.6));
      if (rim > 0) g += rim * Math.max(0, p.level + 0.07 - g);
      water = Math.max(water, p.level);
    }
    return { ground: g, depth: water - g };
  }
}
