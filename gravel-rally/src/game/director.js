// The television director. Knows the whole drive beforehand, so it can put a camera where the car is about to do
// something, cut between them like a rally broadcast, and slow time down for the moments worth it.
import * as THREE from 'three';
import { clamp, damp, lerp, noise1, rng, sat, smoothstep, wrapPi } from '../core/util.js';

export const CAMS = { tv: 'TV cameras', heli: 'Helicopter', track: 'Trackside', front: 'Ahead of the car', onboard: 'On board', cockpit: 'In the cockpit', chase: 'Chase' };
const NAMES = { track: 'Trackside', low: 'Road level', far: 'Long lens', crane: 'Crane', heli: 'Helicopter', high: 'Helicopter', swoop: 'Helicopter', front: 'Ahead of the car', side: 'Alongside', wheel: 'On board', bonnet: 'On board', tail: 'On board', chase: 'Chase', seat: 'In the cockpit', orbit: 'Close-up', water: 'Road level' };
const ON = new Set(['wheel', 'bonnet', 'tail', 'chase', 'seat']), WETS = new Set(['wheel', 'chase', 'front', 'water', 'low', 'bonnet']);
// How slow each kind of moment runs, and from when to when around it, in seconds.
const SLOW = { jump: [0.26, 0.5, 0.45], crash: [0.17, 0.12, 1.15], splash: [0.2, 0.14, 0.7], slide: [0.42, 0.5, 0.8] };

export class Director {
  constructor(tape, land, veg) { this.tape = tape; this.land = land; this.veg = veg; this.mode = 'tv'; this.slow = 'auto'; this.P = new THREE.Vector3(); this.L = new THREE.Vector3(); this.up = new THREE.Vector3(0, 1, 0); this.fov = 40; this.clock = 0; this.shots = []; this.stars = []; this.i = -1; }

  // ---- the running order --------------------------------------------------------------------------
  plan(mode = this.mode) {
    this.mode = mode; const T = this.tape, end = T.length, R = rng(((T.n * 7 + T.first) % 9973) + 11), all = T.highlights(), S = this.stars = []; this.all = all;
    // The best moments, well apart.
    for (const h of [...all].sort((a, b) => b.k - a.k)) if (h.k > 0.55 && !S.some((o) => Math.abs(o.t - h.t) < 7)) S.push(h); S.sort((a, b) => a.t - b.t);
    const cuts = T.ev.filter((e) => e.type === 'cut' && e.t > T.start + 0.5).map((e) => e.t); this.cuts = cuts;
    // Standing still makes poor television.
    this.dull = []; let from = -1; for (let i = T.first; i <= T.n; i += 6) { const v = i < T.n ? T.at(i / 60, this._o || (this._o = {})).v : 99; if (v < 0.8) { if (from < 0) from = i / 60; } else if (from >= 0) { if (i / 60 - from > 3) this.dull.push([from + 1.6, i / 60 - 0.5]); from = -1; } }
    const shots = this.shots = []; let t = T.start, a = '', b = ''; const add = (type, t1, star) => { shots.push({ type, t0: t, t1: Math.min(t1, end), star, seed: 1 + Math.floor(R() * 1e6) }); b = a; a = type; t = t1; };
    while (t < end - 0.05) {
      const cut = cuts.find((c) => c > t + 0.02) ?? 1e9;
      if (mode === 'chase' || mode === 'cockpit') { add(mode === 'chase' ? 'chase' : 'seat', Math.min(1e9, cut)); continue; } if (mode === 'heli') { add(R() < 0.72 ? 'heli' : 'high', Math.min(t + 9 + 6 * R(), cut)); continue; } if (mode === 'front') { add('front', Math.min(t + 12, cut)); continue; } if (mode === 'onboard') { add(['wheel', 'bonnet', 'tail', ...(this.seat && this.seat() ? ['seat', 'seat'] : [])].filter((k) => k !== a)[Math.floor(R() * (this.seat && this.seat() ? (a === 'seat' ? 3 : 4) : a ? 2 : 3))], Math.min(t + 6 + 3 * R(), cut)); continue; } if (mode === 'track') { add(R() < 0.7 ? 'track' : 'low', Math.min(t + 3.6 + 2 * R(), cut)); continue; }
      const h = S.find((o) => o.t > t + 0.05), lead = h ? { crash: 0.9, jump: 1.3, splash: 1.5, slide: 1.4 }[h.type] : 0;
      if (h && h.t - t < lead + 1.9) { add({ crash: 'orbit', jump: R() < 0.7 ? 'low' : 'side', splash: 'water', slide: R() < 0.6 ? 'low' : 'track' }[h.type], Math.min(h.t + { crash: 2.4, jump: 1.3, splash: 1.3, slide: 1.5 }[h.type], cut), h); continue; }
      const p = this.land.tour.at(T.at(t, this._o || (this._o = {})).x, this._o.z, this._w || (this._w = [0, 0, 0, 0])) || this._w, open = sat(p[2] + p[3]), v = this._o.v, W = v < 5 ? { heli: 2, track: 2, crane: 2 } : { track: 3.2, low: 2.2, heli: 2.2 + open, high: 0.7 + open, swoop: 0.9, front: 2.3, side: 1.2, wheel: 1.5, bonnet: 0.5, tail: 0.8, chase: 0.8, crane: 1.1, far: 2.2 * open };
      if (v > 5 && this.seat && this.seat()) W.seat = 2.6;
      let sum = 0; for (const k in W) { if (k === a || k === b) W[k] = 0; sum += W[k]; } let q = R() * sum, type = 'track'; for (const k in W) if ((q -= W[k]) <= 0) { type = k; break; }
      let t1 = t + { track: 3.7, low: 2.9, heli: 5.5, high: 4.6, swoop: 4.4, front: 4.4, side: 3.4, wheel: 3.2, bonnet: 3, tail: 3, seat: 4.2, chase: 3.8, crane: 4, far: 4.8 }[type] * (0.85 + 0.4 * R()); if (h && t1 > h.t - lead - 1.6) t1 = h.t - lead; add(type, Math.min(t1, cut));
    }
    this.i = -1;
  }
  /** 0 in the woods, 1 where there is a view. */
  open(p) { const w = this.land.tour.at(p.x, p.z, this._w || (this._w = [0, 0, 0, 0])) || this._w; return sat(w[2] + w[3]); }
  at(t) { let i = this.i; const S = this.shots; if (i >= 0 && S[i] && t >= S[i].t0 && t < S[i].t1) return i; for (i = 0; i < S.length - 1; i++) if (t < S[i].t1) break; return i; }

  /** Speed of time at t: 1 is life. */
  rate(t) {
    if (this.slow === 'half') return 0.5; if (this.slow === 'quarter') return 0.25; for (const d of this.dull) if (t > d[0] && t < d[1]) return 5; if (this.slow === 'off') return 1;
    let r = 1; for (const h of this.stars) { const [k, a, b] = SLOW[h.type], d = t - h.t; if (d < -a - 0.3 || d > b + 0.5) continue; r = Math.min(r, lerp(1, k, smoothstep(-a - 0.22, -a, d) * (1 - smoothstep(b, b + 0.45, d)))); } return r;
  }

  // ---- where to stand ------------------------------------------------------------------------------
  /** Something between here and there? 0 is a clear view. */
  _blocked(x, y, z, a, wide = 0, short = 2.2) {
    const dx = a.x - x, dy = a.y + 0.3 - y, dz = a.z - z, L = Math.hypot(dx, dz), out = this._l || (this._l = []); let n = 0; if (L < 2) return 0; const st = Math.max(2.6, L / 26);
    for (let d = 0.5; d < L - short; d += d < 2 ? 0.7 : st) { const k = d / L, px = x + dx * k, pz = z + dz * k, py = y + dy * k; if (this.land.height(px, pz, this._i || (this._i = {})) > py - 0.12) n += 2; out.length = 0; this.veg.solids(px, pz, 2.2, out); for (const s of out) { if (s.dead || s.y + s.h < py - 0.2) continue; const u = clamp(((s.x - x) * dx + (s.z - z) * dz) / (L * L), 0, 1); if (Math.hypot(x + dx * u - s.x, z + dz * u - s.z) < s.r + (s.kind === 'rock' ? 0.25 : 0.6) + (s.kind === 'tree' ? wide : 0)) n += 0.6; } }
    return n;
  }
  _room(x, z, r) { const out = this._l2 || (this._l2 = []); out.length = 0; this.veg.solids(x, z, r + 1, out); let n = 0; for (const s of out) n += Math.max(0, r - Math.hypot(s.x - x, s.z - z) + s.r); return n; }

  /** A tripod beside the road that sees the car come and go. */
  _stand(S, o) {
    const T = this.tape, R = rng(S.seed), A = {}, B = {}, C = {}, land = this.land, dur = S.t1 - S.t0; let best = null; T.at(S.t0, A); T.at(S.t1 - 0.05, C);
    for (let n = 0; n < o.tries; n++) {
      const tm = o.at !== undefined ? o.at : S.t0 + dur * lerp(0.42, 0.78, R()); T.at(tm, B); const s = B.s + (o.ds ? lerp(o.ds[0], o.ds[1], R()) : 0), r = land.road.sample(s, {}), sd = o.side && n < o.tries * 0.6 ? o.side : R() < 0.5 ? 1 : -1, lat = sd * (r.hw + lerp(o.lat[0], o.lat[1], R())), x = r.x + Math.cos(r.th) * lat, z = r.z - Math.sin(r.th) * lat, g = land.height(x, z, {}), y = Math.max(g, o.far ? -1e9 : r.y - 0.3) + lerp(o.h[0], o.h[1], R());
      // The car itself must not run the camera over.
      let near = 99; for (let q = S.t0; q < S.t1; q += 0.12) { const a = T.at(q, this._q || (this._q = {})); near = Math.min(near, Math.hypot(a.x - x, a.z - z)); }
      const w = o.far ? 1.7 : 0.2, bad = this._blocked(x, y, z, A, w) + 3 * this._blocked(x, y, z, B, w) + 1.4 * this._blocked(x, y, z, C, w) + this._room(x, z, 1.5) * 4 + (near < 2.1 ? 30 : 0) + Math.max(0, near - (o.max || 9)) * 0.25 + Math.abs(g - r.y) * (o.far ? 0 : 0.5) + n * 0.03; if (!best || bad < best.bad) best = { x, y, z, bad, near }; if (bad < 0.12) break;
    }
    return best;
  }

  _enter(S) {
    const T = this.tape, o = S.star ? T.at(S.star.t, {}) : null, r = S.star ? this.land.road.sample(o.s + 6, {}) : null, bend = r && Math.abs(r.k) > 0.004 ? -Math.sign(r.k) : 0; S.lag = 0; const R = rng(S.seed + 5); S.r = [R(), R(), R(), R()]; { const wide = S.type === 'low' || S.type === 'water' || S.type === 'orbit' || S.type === 'side' || S.type === 'front', ana = wide && R() < 0.45; S.glass = ana ? { N: 1.8, sq: 0.62, blades: 0 } : { N: [1.4, 2, 2.8][Math.floor(R() * 3)], sq: 1, blades: [0, 6, 8][Math.floor(R() * 3)] }; S.rack = !S.star && R() < 0.4 ? (R() < 0.5 ? 2.4 : 0.45) : 1; } let type = S.type;
    if (type === 'track') S.p = this._stand(S, { tries: 14, lat: [1.0, 4.2], h: [0.9, 2.3], side: bend }); else if (type === 'crane') S.p = this._stand(S, { tries: 12, lat: [1.0, 3], h: [0.6, 0.8] });
    else if (type === 'low') S.p = this._stand(S, { tries: 14, lat: [0.5, 1.8], h: [0.28, 0.5], side: bend, at: S.star ? S.star.t + (S.star.type === 'jump' ? 0.28 : 0.45) : undefined, max: 6 }); else if (type === 'water') S.p = this._stand(S, { tries: 14, lat: [0.2, 1.4], h: [0.32, 0.6], at: S.star.t, ds: [5, 11], max: 7 });
    else if (type === 'far') { S.p = this._stand(S, { tries: 16, lat: [22, 60], h: [1.6, 6], far: true, max: 70 }); if (S.p.bad > 2) { type = 'heli'; } }
    else if (type === 'side') { let bad = 9; for (const sd of [1, -1]) { let n = 0; for (let t = S.t0; t < S.t1; t += 0.35) { const a = T.at(t, {}), x = a.x + a.hz * sd * 4.6, z = a.z - a.hx * sd * 4.6; n += this._room(x, z, 1.1) * 3 + Math.max(0, this.land.height(x, z, {}) - a.y - 0.1) * 2; } if (n < bad) { bad = n; S.sd = sd; } } if (bad > 0.8) type = S.star ? 'low' : 'front'; if (type === 'low') S.p = this._stand(S, { tries: 14, lat: [0.5, 1.8], h: [0.28, 0.5], at: S.star.t + 0.28, max: 6 }); }
    else if (type === 'orbit') { // round the wreck, on the side with room
      const a = T.at(S.star.t + 0.5, {}), h = Math.atan2(a.hx, a.hz); let best = null; for (let n = 0; n < 14; n++) { const a0 = h + (n / 14) * 6.283, sp = n & 1 ? 1 : -1; let bad = Math.abs(wrapPi(a0 + sp * 0.5 - h)) * 0.25; for (let k = 0; k <= 4; k++) { const q = a0 + sp * k * 0.3, x = a.x + Math.sin(q) * 5, z = a.z + Math.cos(q) * 5; bad += this._room(x, z, 0.9) * 2 + this._blocked(x, a.y + 1.1, z, a, 0.35, 0.4) * 2.5 + Math.max(0, this.land.height(x, z, {}) - a.y - 0.8) * 2; } if (!best || bad < best.bad) best = { a0, sp, bad }; } S.o = best; }
    if (type === 'heli' || type === 'high') { // a line of flight that keeps the crowns of the trees out of the way
      const hi = type === 'high', a = {}, b = {}, wide = this.open(T.at(S.t0, a)); let best = null; for (let n = 0; n < 14; n++) { const D = hi ? 17 : lerp(12, lerp(17, 22, wide), R()), H = hi ? lerp(21, 27, R()) : lerp(6, lerp(12, 10, wide), R()), off = (n === 0 ? 0 : (R() - 0.5) * 2) * lerp(0.42, hi ? 1.4 : 1.1, wide); let bad = Math.abs(off) * -0.25 * wide; for (const u of [0.05, 0.35, 0.65, 0.95]) { const t = lerp(S.t0, S.t1, u); T.at(t, a); T.at(t - 0.8, b); const w = Math.hypot(a.x - b.x, a.z - b.z) > 1 ? Math.atan2(a.x - b.x, a.z - b.z) : Math.atan2(a.hx, a.hz), q = w + Math.PI + off, x = a.x + Math.sin(q) * D, z = a.z + Math.cos(q) * D; bad += this._blocked(x, a.y + H, z, a, 2.1) + Math.max(0, this.land.height(x, z, {}) + 2 - a.y - H); } if (!best || bad < best.bad) best = { D, H, off, bad }; if (bad < 0.02 && n > 2) break; } S.f = best; }
    S.as = type; this.first = true;
  }

  // ---- every frame ------------------------------------------------------------------------------------
  /** t: time on the tape. dt: seconds of the tape gone by. real: seconds of the viewer's. pose: the car. Returns true on a cut. */
  frame(t, dt, real, pose) {
    const i = this.at(t), S = this.shots[i]; if (!S) return false; const cut = i !== this.i || this.stale; if (cut) { this.i = i; this.stale = false; this._enter(S); } this.clock += real;
    this.as = S.as; const T = this.tape, P = this.P, L = this.L, p = pose.pos, u = sat((t - S.t0) / Math.max(0.1, S.t1 - S.t0)), as = S.as, r = S.r, X = pose.X, Y = pose.Y, Z = pose.Z, ck = this.clock; this.up.set(0, 1, 0); this.name = NAMES[as]; this.on = ON.has(as); this.wet = WETS.has(as); this.kick = as === 'chase' || as === 'front' || as === 'side' ? 1 : this.on ? 0.5 : 0.35; this.chase = as === 'chase'; this.cockpit = as === 'seat'; this.k = 9; const e = this.first; this.first = false;
    // Where it is heading, without the twitches.
    const c = this._c || (this._c = [{}, {}, {}]); T.at(t - 0.55, c[0]); T.at(t + 0.55, c[1]); T.at(t, c[2]); const jump = Math.hypot(c[1].x - c[0].x, c[1].z - c[0].z), way = jump > 1.5 && jump < 90 ? Math.atan2(c[1].x - c[0].x, c[1].z - c[0].z) : Math.atan2(Z.x, Z.z); this.yaw = e ? way : this.yaw + wrapPi(way - this.yaw) * damp(2.6, dt);
    const sx = jump < 60 ? (c[0].x + c[1].x + c[2].x * 2) / 4 : p.x, sy = jump < 60 ? (c[0].y + c[1].y + c[2].y * 2) / 4 : p.y, sz = jump < 60 ? (c[0].z + c[1].z + c[2].z * 2) / 4 : p.z, floor = (h) => { const g = this.land.height(P.x, P.z, this._h || (this._h = {})) + h; if (P.y < g) P.y = g; }, frame = (half, lo = 8, hi = 58) => clamp((Math.atan(half / Math.max(1, P.distanceTo(p))) * 360) / Math.PI, lo, hi);
    let hand = 0.004;
    if (as === 'chase' || as === 'seat') { this.k = 0; this.lens = ''; return cut; }      // the driving camera has no lens to focus
    if (as === 'track' || as === 'low' || as === 'water' || as === 'far' || as === 'crane') {
      P.set(S.p.x, S.p.y + (as === 'crane' ? 6.5 * smoothstep(0.1, 1, u) : 0), S.p.z); const d = P.distanceTo(p), lead = as === 'far' ? 0.12 : as === 'water' ? -0.05 : 0.05; L.set(p.x + c[2].vx * lead, p.y + (as === 'low' || as === 'water' ? 0.25 : 0.1), p.z + c[2].vz * lead);
      const half = as === 'far' ? 3.4 + r[1] * 2.5 : as === 'crane' ? 3.4 : as === 'water' ? 3.0 : as === 'low' ? 2.0 + r[1] : 2.1 + r[1] * 1.5; this.fov = frame(half * (S.star ? 0.92 : 1), as === 'far' ? 6 : 9, as === 'low' || as === 'water' ? 66 : 56); hand = as === 'far' ? 0.0011 : 0.0045; this.k = as === 'far' ? 5 : clamp(26 / d * 6, 5, 16);
    } else if (as === 'heli' || as === 'high' || as === 'swoop') {
      const hi = as === 'high', sw = as === 'swoop' ? smoothstep(0, S.sw || 0.85, u) : 0, F = S.f, D = F ? F.D : lerp(24, 8, sw), H = F ? F.H : lerp(19, 2.9, sw), off = F ? F.off + 0.10 * Math.sin(ck * 0.3 + r[2] * 6.28) : 0.35 * (1 - sw) * (r[2] < 0.5 ? 1 : -1), a = this.yaw + Math.PI + off;
      P.set(sx + Math.sin(a) * D + noise1(ck * 0.3) * 0.5, sy + H + noise1(ck * 0.26 + 9) * 0.4, sz + Math.cos(a) * D + noise1(ck * 0.28 + 40) * 0.5); floor(2.4); const f = lerp(hi ? 2 : 1.2, 1.5, sw); L.set(p.x + Math.sin(this.yaw) * f, p.y + (hi ? 0 : lerp(1.1, 0.5, sw)), p.z + Math.cos(this.yaw) * f); this.fov = hi ? 36 : as === 'swoop' ? lerp(40, 52, sw) : lerp(34, 47, r[3]); this.up.set(Math.cos(this.yaw) * noise1(ck * 0.2 + 70) * 0.05, 1, -Math.sin(this.yaw) * noise1(ck * 0.2 + 70) * 0.05); hand = 0.0012; this.k = 4;
    } else if (as === 'front') {
      // Rides ahead on the very line the car is about to take.
      const D = lerp(5.6, 8, r[0]), q = this._q2 || (this._q2 = {}); let ok = false, stop = this.cuts.find((x) => x > t) ?? 1e9; for (let k = 0.08; k < 2.6 && t + k < Math.min(stop, T.length) - 0.03; k += 0.04) { T.at(t + k, q); if (Math.hypot(q.x - p.x, q.z - p.z) > D) { ok = true; break; } }
      if (!ok) { q.x = p.x + Math.sin(this.yaw) * D; q.y = p.y; q.z = p.z + Math.cos(this.yaw) * D; } const tx = q.x + Math.cos(this.yaw) * (r[1] - 0.5) * 2.2, ty = q.y + lerp(0.35, 1.3, r[2]), tz = q.z - Math.sin(this.yaw) * (r[1] - 0.5) * 2.2, a = damp(7, dt); if (e) P.set(tx, ty, tz); else { P.x += c[2].vx * dt; P.y += c[2].vy * dt * 0.6; P.z += c[2].vz * dt; P.x += (tx - P.x) * a; P.y += (ty - P.y) * a; P.z += (tz - P.z) * a; } floor(0.4); L.set(p.x, p.y + 0.18, p.z); this.fov = lerp(40, 50, r[3]); this.k = 9;
    } else if (as === 'side') {
      const a = this.yaw + S.sd * (Math.PI / 2 - lerp(0.35, -0.3, u)), D = 4.7; P.set(sx + Math.sin(a) * D, sy + 0.35 + r[1] * 0.5, sz + Math.cos(a) * D); floor(0.35); L.set(p.x + Math.sin(this.yaw) * 0.3, p.y + 0.12, p.z + Math.cos(this.yaw) * 0.3); this.fov = 52; this.k = 8;
    } else if (as === 'orbit') {
      const o = S.o; S.turn = (S.turn || 0) + real * 0.24; const a = o.a0 + o.sp * Math.min(S.turn, S.far || 1.2), D = lerp(5.6, 4.5, sat(S.turn)); P.set(p.x + Math.sin(a) * D, p.y + 0.85 + 0.25 * Math.sin(S.turn), p.z + Math.cos(a) * D); floor(0.4); L.set(p.x, p.y + 0.12, p.z); this.fov = 46; this.k = 12; hand = 0.002;
    } else { // bolted to the car
      const at = as === 'wheel' ? [S.sd2 || (S.sd2 = r[0] < 0.5 ? 1 : -1), 1.22, 0.10, -1.72, 0.92, -0.12, 1.7, 64] : as === 'bonnet' ? [1, 0, 0.86, 0.30, 0, 0.42, 8, 64] : [1, 0.42, 0.92, -0.95, 0, -0.1, -9, 66], s = at[0], put = (v, x, y, z) => v.set(p.x + X.x * x + Y.x * y + Z.x * z, p.y + X.y * x + Y.y * y + Z.y * z, p.z + X.z * x + Y.z * y + Z.z * z); put(P, at[1] * s, at[2], at[3]); put(L, at[4] * s, at[5], at[6]); this.up.set(lerp(0, Y.x, 0.8), 1, lerp(0, Y.z, 0.8)); if (as === 'wheel') this.up.copy(Y); this.fov = at[7]; hand = 0.0016 + 0.0045 * sat(c[2].v / 30); this.k = 0;
    }
    // The glass: how long it is, how wide open, and somebody pulling focus.
    if (this.k > 0) { const G = S.glass, f = 12 / Math.tan((this.fov * Math.PI) / 360), F = Math.max(1.5, P.distanceTo(p)); S.age = (S.age || 0) + real; this.k = clamp((f * f) / (G.N * (F * 1000 - f)) / 24 * 2100, 1.5, 26) * (as === 'high' ? 0.4 : 1); this.fz = F * lerp(S.rack, 1, smoothstep(0.15, 0.75, S.age)); this.sq = G.sq; this.blades = G.blades; if (e) this.lens = `${f < 60 ? Math.round(f) : Math.round(f / 5) * 5} mm f/${G.N}`; } else this.lens = '';
    // A person holds it, or a machine shakes it.
    const d = P.distanceTo(L), w = hand * d; if (!this.on) { L.x += noise1(ck * 1.1 + S.seed) * w; L.y += noise1(ck * 1.3 + S.seed + 30) * w; L.z += noise1(ck * 1.2 + S.seed + 60) * w; } else { L.x += noise1(ck * 17) * w; L.y += noise1(ck * 19 + 30) * w; }
    return cut;
  }
}
