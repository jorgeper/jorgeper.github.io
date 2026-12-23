// The whole drive, kept so that it can be watched again. What is kept is the car itself, sixty times a second, with every
// blow it took and every change in the weather. Dust, mud, water and sound are made anew from that when it plays.
import { clamp } from '../core/util.js';

const HZ = 60, STEPS = 4, SURFS = ['gravel', 'mud', 'grass', 'snow', 'deep', 'sand', 'rock', 'water'], CHUNK = 60 * HZ, MAX = 30;      // half an hour, in minutes
const WH = ['steer', 'w', 'c', 'L', 'fz', 'slip', 'slipX', 'slipY', 'depth', 'sink', 'rut', 'fresh', 'mud', 'k', 'vx', 'vy'], NW = WH.length + 5;
const SC = ['rpm', 'gear', 'shiftT', 'shiftTo', 's', 'lat', 'beta', 'vF', 'steerNow', 'boost', 'limiter', 'load', 'throttle', 'scrape', 'roadTh', 'roadHw', 'grounded', 'airTime', 'speed'], IN = ['steer', 'throttle', 'brake', 'hand'], LIVE = ['snow', 'wet', 'flood', 'fresh'];
const STEPPED = new Set(['gear', 'shiftTo', 'grounded']), I_IN = 13, I_SC = I_IN + 4, I_LV = I_SC + SC.length, I_G = I_LV + 4, I_W = I_G + 1, N = I_W + NW * 4;

export class Tape {
  constructor(car, crash, wx, land) { this.car = car; this.crash = crash; this.wx = wx; this.land = land; this.on = false; this.mute = false; this.clear(); this._hook(); }
  clear() { this.dirt = []; this.chunks = []; this.first = 0; this.n = 0; this.k = 0; this.ev = []; this.base = null; this._cut = true; this._a = null; }
  get length() { return this.n / HZ; }
  get start() { return this.first / HZ; }

  /** Note every blow, breakage and repair as it happens. */
  _hook() {
    const C = this.crash, hit = C.hit.bind(C), snap = C._snap.bind(C), soft = C._soft.bind(C), reset = C.reset.bind(C), tear = C.tear.bind(C); let inside = 0, busy = 0; const o = (v) => ({ x: v.x, y: v.y, z: v.z });
    C.hit = (p, n, v, kind, wp, wn, s, b) => { if (this.on) this.ev.push({ t: this.n / HZ, type: 'hit', by: inside > 0 || kind === 'ground', a: [o(p), o(n), v, kind, o(wp), o(wn), null, b ? { r: b.r, top: b.top } : null] }); busy++; hit(p, n, v, kind, wp, wn, s, b); busy--; };
    // Only what the wind tears off needs a note of its own; the rest follows from the blows.
    C.tear = (k, wn, up) => { if (this.on && !busy && !C.gone[k]) this.ev.push({ t: this.n / HZ, type: 'tear', a: [k, { x: wn.x, z: wn.z }, up] }); tear(k, wn, up); };
    C._snap = (s, ...a) => { if (this.on) this.ev.push({ t: this.n / HZ, type: 'snap', x: s.x, z: s.z, sp: s.sp, a }); inside++; snap(s, ...a); inside--; };
    C._soft = (s, ...a) => { if (this.on) this.ev.push({ t: this.n / HZ, type: 'soft', x: s.x, z: s.z, a }); inside++; soft(s, ...a); inside--; };
    C.reset = () => { if (this.on) this.ev.push({ t: this.n / HZ, type: 'reset' }); reset(); }; this._raw = { hit, snap, soft, reset, tear };
  }
  cut() { this._cut = true; }

  /** Once per physics step while driving. */
  step() {
    const c = this.car; if (c.events.length !== this._ne) { for (let i = c.events.length < (this._ne || 0) ? 0 : this._ne || 0; i < c.events.length; i++) this.ev.push({ t: this.n / HZ, type: 'car', e: { ...c.events[i] } }); this._ne = c.events.length; }
    if (this.k++ % STEPS) return; if (!this.base) this.base = { x: Math.round(c.pos.x), z: Math.round(c.pos.z) };
    const W = this.wx; if (W.a !== this._a || W.b !== this._b) { this._a = W.a; this._b = W.b; this.ev.push({ t: this.n / HZ, type: 'wx', a: W.a, b: W.b, m: W.t, dur: W.dur }); }
    if (this._cut) { this._cut = false; this.ev.push({ t: this.n / HZ, type: 'cut' }); }
    const ci = Math.floor(this.n / CHUNK), F = this.chunks[ci] || (this.chunks[ci] = new Float32Array(CHUNK * N)); let i = (this.n % CHUNK) * N;
    F[i++] = c.pos.x - this.base.x; F[i++] = c.pos.y; F[i++] = c.pos.z - this.base.z; F[i++] = c.q.x; F[i++] = c.q.y; F[i++] = c.q.z; F[i++] = c.q.w; F[i++] = c.vel.x; F[i++] = c.vel.y; F[i++] = c.vel.z; F[i++] = c.w.x; F[i++] = c.w.y; F[i++] = c.w.z;
    for (const k of IN) F[i++] = c.input[k]; for (const k of SC) F[i++] = +c[k] || 0; for (const k of LIVE) F[i++] = this.land.live[k]; F[i++] = W.gust;
    for (const w of c.wheels) { for (const k of WH) F[i++] = w[k] || 0; F[i++] = w.contact ? 1 : 0; let s = SURFS.indexOf(w.surf); if (s < 0) { SURFS.push(w.surf); s = SURFS.length - 1; } F[i++] = s; F[i++] = w.px - c.pos.x; F[i++] = w.py - c.pos.y; F[i++] = w.pz - c.pos.z; }
    this.n++; if (ci - Math.floor(this.first / CHUNK) >= MAX) { this.chunks[Math.floor(this.first / CHUNK)] = null; this.first = (Math.floor(this.first / CHUNK) + 1) * CHUNK; }
  }

  row(i) { i = clamp(i, this.first, this.n - 1); const F = this.chunks[Math.floor(i / CHUNK)]; return F.subarray((i % CHUNK) * N, (i % CHUNK + 1) * N); }
  /** Where the car was: {x, y, z, s, lat, v, beta, hx, hz}. */
  at(t, o = {}) { const f = t * HZ, i = Math.floor(f), k = f - i, a = this.row(i), b = this.row(i + 1), l = (j) => a[j] + (b[j] - a[j]) * k; o.x = l(0) + this.base.x; o.y = l(1); o.z = l(2) + this.base.z; o.vx = l(7); o.vy = l(8); o.vz = l(9); o.s = l(I_SC + 4); o.lat = l(I_SC + 5); o.beta = l(I_SC + 6); o.v = l(I_SC + 18); const x = l(3), y = l(4), z = l(5), w = l(6); o.hx = 2 * (x * z + w * y); o.hz = 1 - 2 * (x * x + y * y); return o; }

  /** Put the car back the way it was at time t. */
  pose(t) {
    const c = this.car, f = clamp(t * HZ, this.first, this.n - 1.001), i = Math.floor(f), a = this.row(i), b = this.row(i + 1), jump = Math.abs(a[0] - b[0]) + Math.abs(a[2] - b[2]) > 4, k = jump ? 0 : f - i, l = (j) => a[j] + (b[j] - a[j]) * k;
    { const h = 1 / HZ, k2 = k * k, k3 = k2 * k, u = (p, v) => (2 * k3 - 3 * k2 + 1) * a[p] + (k3 - 2 * k2 + k) * h * a[v] + (3 * k2 - 2 * k3) * b[p] + (k3 - k2) * h * b[v]; if (jump) { c.pos.x = a[0] + this.base.x; c.pos.y = a[1]; c.pos.z = a[2] + this.base.z; } else { c.pos.x = u(0, 7) + this.base.x; c.pos.y = u(1, 8); c.pos.z = u(2, 9) + this.base.z; } } const s = a[3] * b[3] + a[4] * b[4] + a[5] * b[5] + a[6] * b[6] < 0 ? -1 : 1; let q = [3, 4, 5, 6].map((j) => a[j] + (b[j] * s - a[j]) * k); const m = Math.hypot(...q); c.q.x = q[0] / m; c.q.y = q[1] / m; c.q.z = q[2] / m; c.q.w = q[3] / m;
    c.vel.x = l(7); c.vel.y = l(8); c.vel.z = l(9); c.w.x = l(10); c.w.y = l(11); c.w.z = l(12); IN.forEach((n, j) => { c.input[n] = l(I_IN + j); }); SC.forEach((n, j) => { c[n] = STEPPED.has(n) ? a[I_SC + j] : l(I_SC + j); }); c._axes(); c._save();
    const L = this.wx.tape || (this.wx.tape = {}); LIVE.forEach((n, j) => { L[n] = l(I_LV + j); }); L.gust = l(I_G);
    c.wheels.forEach((w, j) => { const o = I_W + j * NW; WH.forEach((n, h) => { w[n] = l(o + h); }); const p = o + WH.length; w.contact = a[p] > 0.5; w.surf = SURFS[a[p + 1]]; w.px = c.pos.x + l(p + 2); w.py = c.pos.y + l(p + 3); w.wl = w.py + w.depth + w.sink; w.pz = c.pos.z + l(p + 4); w.cPrev = w.c; });
  }

  /** Let everything noted between t0 and t1 happen again. */
  play(t0, t1) {
    let cut = false; for (const e of this.ev) { if (e.t < t0) continue; if (e.t >= t1) break; if (e.type === 'cut' && e.t > t0 + 0.02) cut = true; this._do(e); } return cut;
  }
  _do(e) {
    const C = this.crash, R = this._raw, find = (list) => { let b = null, d = 1.2; for (const s of list) { const q = Math.hypot(s.x - e.x, s.z - e.z); if (q < d && !s.dead) { d = q; b = s; } } return b; };
    if (e.type === 'hit') { if (!e.by) R.hit(...e.a); } else if (e.type === 'tear') R.tear(...e.a); else if (e.type === 'reset') R.reset(); else if (e.type === 'car') { this.car.events.push({ ...e.e }); } else if (e.type === 'wx') this._weather(e, e.t);
    else if (e.type === 'snap') { const s = find(C.veg.solids(e.x, e.z, 2, [])); if (s) { const v = { ...this.car.vel }, w = { ...this.car.w }; R.snap(s, ...e.a); Object.assign(this.car.vel, v); Object.assign(this.car.w, w); } }
    else if (e.type === 'soft' && C.props) { const l = []; C.props.solids(e.x, e.z, 3, l); const s = find(l); if (s) { const v = { ...this.car.vel }, w = { ...this.car.w }; R.soft(s, ...e.a); Object.assign(this.car.vel, v); Object.assign(this.car.w, w); } }
  }
  _weather(e, t) { const W = this.wx; W.a = e.a; W.b = e.b; W.t = e.b ? clamp(e.m + (t - e.t) / (e.dur || 20), 0, 1) : 0; W.dur = e.dur || 20; }

  /** Weather and damage as they stood at time t, without any of the drama. */
  settle(t) {
    const C = this.crash; this._raw.reset(); C.quiet = true; let w = null; for (const e of this.ev) { if (e.t > t) break; if (e.type === 'wx') w = e; else if (e.type === 'hit') this._raw.hit(...e.a); else if (e.type === 'tear') this._raw.tear(...e.a); else if (e.type === 'reset') this._raw.reset(); } C.quiet = false; C.hits.length = 0; this.car.events.length = 0; if (w) this._weather(w, t);
  }

  /** The car exactly as it is now, to carry on from later. */
  hold() { const c = this.car, o = { v: {}, w: [] }, copy = (v) => (Array.isArray(v) ? v.slice() : typeof v === 'object' && v ? JSON.parse(JSON.stringify(v)) : v); for (const k of ['pos', 'vel', 'w', 'q', 'prev', 'input', 'damage', 'bent', 'flat']) o.v[k] = copy(c[k]); for (const k in c) if (['number', 'boolean', 'string'].includes(typeof c[k])) o.v[k] = c[k]; for (const w of c.wheels) { const q = {}; for (const k in w) if (['number', 'boolean', 'string'].includes(typeof w[k])) q[k] = w[k]; o.w.push(q); } o.live = { ...this.land.live }; o.wx = { a: this.wx.a, b: this.wx.b, t: this.wx.t, dur: this.wx.dur, hold: this.wx.hold }; o.t = this.length; o.body = this.crash.save(); return o; }
  back(o) { const c = this.car; this.crash.load(o.body); this.crash.hits.length = 0; for (const k in o.v) { const v = o.v[k]; if (typeof v === 'object' && v) { if (Array.isArray(v)) c[k] = v.slice(); else Object.assign(c[k], JSON.parse(JSON.stringify(v))); } else c[k] = v; } c.wheels.forEach((w, i) => Object.assign(w, o.w[i])); c._axes(); this.wx.tape = null; Object.assign(this.land.live, o.live); Object.assign(this.wx, o.wx); c.events.length = 0; this._ne = 0; }

  /** What is worth seeing again: big air, big hits, big splashes, long slides. [{t, type, k}] in order. */
  highlights() {
    const H = []; let slide = 0, best = 0, bt = 0, wet = 0; const add = (t, type, k) => { const l = H[H.length - 1]; if (l && t - l.t < 2.2) { if (k > l.k) { l.t = t; l.type = type; l.k = k; } } else H.push({ t, type, k }); };
    const E = this.ev.filter((e) => e.t >= this.start && ((e.type === 'hit' && !e.by) || e.type === 'snap' || (e.type === 'car' && (e.e.type === 'jump')))).map((e) => (e.type === 'car' ? { t: e.t - e.e.air * 0.6, type: 'jump', k: e.e.air * 1.6 } : { t: e.t, type: 'crash', k: e.type === 'snap' ? 0.5 : (e.a[2] / 9) * (e.a[3] === 'soft' ? 0.5 : 1) })).filter((e) => e.k > 0.42);
    let j = 0; for (let i = this.first; i < this.n; i += 3) { const t = i / HZ, a = this.row(i), v = a[I_SC + 18], b = Math.abs(a[I_SC + 6]); while (j < E.length && E[j].t <= t) { add(E[j].t, E[j].type, E[j].k); j++; } let d = 0; for (let q = 0; q < 4; q++) d = Math.max(d, a[I_W + q * NW + 8]); const w = d > 0.035 && v > 11; if (w && !wet) add(t + 0.12, 'splash', 0.5 + d * 4 + v * 0.012); wet = w ? 6 : Math.max(0, wet - 1);
      if (b > 0.32 && v > 9) { slide += 3 / HZ; if (b > best) { best = b; bt = t; } } else { if (slide > 1.1) add(bt, 'slide', 0.25 + slide * 0.18 + best * 0.4); slide = 0; best = 0; } }
    return H;
  }

  /** How filthy the car was, noted every couple of seconds. */
  noteDirt(cake, S) { const t = this.length, l = this.dirt[this.dirt.length - 1]; if (l && t - l.t < 2) return; this.dirt.push({ t, cake: cake.t.slice(), wet: cake.wet, col: cake.col.slice(), dirt: S.uDirt.value, dust: S.uDust.value, bugs: S.uBugs.value }); }
  dirtAt(t) { let b = null; for (const d of this.dirt) { if (d.t > t + 0.01) break; b = d; } return b; }
}
