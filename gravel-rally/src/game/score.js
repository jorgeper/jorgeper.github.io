// What a run is worth. Slides, jumps, splashes and near misses fill a pot; doing one thing after another without a pause
// raises what the pot is multiplied by; a quiet moment banks it, and a crash loses whatever is not banked yet.
// Against the clock, only checkpoints give more time.
import { clamp, lerp, sat } from '../core/util.js';

export const START_TIME = 60, SPACING = 880;
/** Links in a chain, and what they multiply it by: easy to start, hard to get to ten. */
const STEPS = [0, 1, 2, 3, 5, 7, 10, 13, 17, 21], times = (n) => { let x = 0; while (x < STEPS.length && n >= STEPS[x] + (x > 0 ? 1 : 0)) x++; return Math.max(1, x); };
/** Easy does the braking for you, so what you do yourself is worth a little less; Hard is worth more. Real is a sport of its own. */
const WORTH = { easy: 0.8, medium: 1, hard: 1.25, '': 1.6 };
// How fast a decent driver gets round, per way of driving: grip in bends (m/s2), braking, share of the engine that reaches the road.
const PACE = { arcade: { grip: 13.2, brake: 8.3, pull: 0.60 }, rally: { grip: 10.0, brake: 7.2, pull: 0.56 }, real: { grip: 5.6, brake: 4.4, pull: 0.40 } };

/** Seconds a decent driver needs from a to b, entering at v0 m/s. Bends set the speed, engine and brakes how quickly it changes. */
export function par(road, a, b, v0, { car, mode = 'rally', white = 0, wet = 0 }) {
  const P = PACE[mode] || PACE.rally, S = 6, n = Math.max(1, Math.ceil((b - a) / S)), V = new Float32Array(n + 1), g = P.grip * (1 - 0.14 * white - 0.05 * wet), top = (car.spec.id === 'wrc' ? 48 : 43) * Math.sqrt(car.eng.top), pw = (car.spec.hp * car.eng.torque * 746 * P.pull) / car.spec.mass;
  for (let i = 0; i <= n; i++) V[i] = Math.min(top, Math.sqrt(g / Math.max(1e-4, Math.abs(road.pt(a + i * S).k))));
  for (let i = n - 1; i >= 0; i--) V[i] = Math.min(V[i], Math.sqrt(V[i + 1] ** 2 + 2 * P.brake * S));
  let v = Math.max(3, Math.min(V[0], v0)), t = 0; for (let i = 1; i <= n; i++) { const w = Math.min(V[i], Math.sqrt(v * v + 2 * S * Math.min(6.5, pw / v))); t += (2 * S) / (v + w); v = w; } return t * ((b - a) / (n * S));
}

/** Where the next checkpoint stands: near where it is due, on the straightest clear bit of road. */
export function spot(road, from, every) {
  const at = from + SPACING; let best = at, low = 1e9;
  for (let s = at - 90; s <= at + 90; s += 6) {
    let c = Math.abs(s - at) / 160; for (let u = -24; u <= 24; u += 8) c += Math.abs(road.pt(s + u).k) * 30;
    for (const f of road.features) { const d = Math.abs(f.s - s) - (f.L || 0); if (d < 34) c += f.type === 'ford' || f.type === 'jump' ? 9 : 3; } if (road.zones) for (const z of road.zones) if (z.solid && s > z.a - 26 && s < z.b + 26) c += 9;
    if (Math.abs(s - Math.round(s / every) * every) < 70) c += 9; if (c < low) { low = c; best = s; }
  }
  return Math.round(best);
}

export class Score {
  /** o: { G, car, land, hud, audio, box, props, save, wx, every, mode(), level() } */
  constructor(o) { Object.assign(this, o); this.clock = true; this.rec = o.save.d.rec || {}; this.props.checks = []; }
  get best() { return this.rec[this.mode()] || (this.rec[this.mode()] = {}); }
  get bestScore() { return this.best[this.clock ? 'score' : 'free'] || 0; }

  reset() {
    this.total = 0; this.pot = 0; this.x = this.links = 0; this.wait = 0; this.hold = 1; this.slid = 0; this.what = ''; this.top = { chain: 0, slide: 0, jump: 0, speed: 0 }; this.fresh = new Set(); this.left = START_TIME; this.over = false; this.n = 0; this.next = this.from = 0; this.f = 0; this.given = 0; this.tens = false; this.lastBeep = 99; this.splashT = -9; this.props.checks = []; this.warm = 0; this.hud.score && this.hud.score(0, this.bestScore, true); this.hud.chain && this.hud.chain(null); this.hud.clock && this.hud.clock(this.clock ? START_TIME : null);
  }
  /** Seconds for the stretch behind a checkpoint. Generous at first, and a little less so every time. */
  _allow(a, b) { const W = this.wx, k = { easy: 1.08, medium: 1, hard: 0.98, '': 1 }[this.level()] ?? 1; return par(this.land.road, a, b, 24, { car: this.car, mode: this.mode(), white: sat(W.snowHere), wet: sat(W.now.wet || 0) }) * Math.max(0.62, 1.06 - 0.034 * this.n) * k; }

  /** Something worth points has happened. n: how much; link: does it raise the multiplier? */
  add(what, pts, link = true) {
    if (this.over && !this.pot) return; pts *= WORTH[this.level()] ?? 1; this.pot += pts; this.wait = this.hold = Math.max(1.9, 3.1 - 0.12 * this.x); if (what) this.what = pts > 20 ? `${what}  +${Math.round(pts / 10) * 10}` : what;
    if (link) this.links++; const x = times(this.links); if (x > this.x) { this.x = x; if (x > 1) this.audio.play('bell', 0.10 + 0.012 * this.x, { rate: 0.75 * 2 ** ([0, 2, 4, 7, 9, 12, 14, 16, 19, 21][this.x - 2] / 12), rev: 0.12 }); }
  }
  /** Every frame of a slide: metres gone by, the angle in radians and the speed in m/s. */
  slide(S, m, b, v) {
    const p = m * 10 * clamp((b * 57.3) / 35, 0.4, 1.7) * (v / 22) * (WORTH[this.level()] ?? 1); if (!S.paid) { S.sum = (S.sum || 0) + p; if (S.m < 24) return; S.paid = true; S.side1 = S.n; this.add('Slide', 0); this.pot += S.sum; return; }
    this.pot += p; S.sum += p; this.wait = this.hold = Math.max(1.9, 3.1 - 0.12 * this.x); if (S.n > S.side1) { S.side1 = S.n; this.add(`Slide ×${S.n}`, 0); } this.what = `${S.n > 1 ? `Slide ×${S.n}` : 'Slide'}  ${Math.round(S.m)} m, ${Math.round(b * 57.3)}°`;
  }
  slideDone(S) { this.top.slide = Math.max(this.top.slide, S.m); this._record('slide', Math.round(S.m), 40); }
  jump(air, v) { const m = air * v; this.top.jump = Math.max(this.top.jump, m); this._record('jump', Math.round(m), 12); this.add(`Jump  ${Math.round(m)} m`, 120 + m * 24); return m; }
  splash(k) { if (this.G.time - this.splashT < 4) return; this.splashT = this.G.time; this.add('Splash', 120 + 420 * Math.min(1.2, k)); }
  near(gap) { this.add('Close', 260 + 520 * (1 - sat(gap / 0.45))); }

  /** The pot is safe. */
  bank() {
    if (!this.pot) return 0; const v = Math.round((this.pot * this.x) / 10) * 10, x = this.x; this.pot = this.x = this.links = 0; if (v < 10) { this.hud.chain(null); return 0; }
    this.total += v; this.top.chain = Math.max(this.top.chain, v); this.box.note('bank', { points: v, x, total: this.total }); const big = v > (this.best.chain || 2000) * 1.02; this._record('chain', v, 1000); this.hud.chain(null, v, big);
    this.audio.play('bell', 0.16, { rate: 0.891, rev: 0.2 }); this.audio.play('bell', 0.18, { rate: v > 8000 ? 1.782 : 1.335, at: 0.09, rev: 0.25 }); if (v > 20000) this.audio.play('bell', 0.18, { rate: 2.245, at: 0.18, rev: 0.3 });
    if (big && v > 3000) this.hud.pop('Best chain yet', `${v.toLocaleString('en-US')} points at ×${x}`, 2.6); this._best(); return v;
  }
  /** The pot is gone; what was banked stays. */
  lose(why) { const v = Math.round((this.pot * this.x) / 10) * 10; this.pot = this.x = this.links = 0; if (v < 10) { this.hud.chain(null); return; } this.box.note('lost', { points: v, why }); this.hud.chain(null, -v); this.audio.play('bell', 0.15, { rate: 0.63, rev: 0.2 }); this.audio.play('bell', 0.15, { rate: 0.47, at: 0.13, rev: 0.3 }); }

  _record(k, v, least) { const b = this.best; if (v > (b[k] || 0) && v >= least) { b[k] = v; this.fresh.add(k); this.dirty = true; } }
  _best() { const k = this.clock ? 'score' : 'free'; if (this.total > (this.best[k] || 0)) { if (this.best[k] > 1000 && !this.fresh.has(k)) this.hud.pop('Best score yet', this.total.toLocaleString('en-US')); this.best[k] = this.total; this.fresh.add(k); this.dirty = true; } }
  store() { if (this.dirty) { this.dirty = false; this.save.put('rec', this.rec); } }

  update(dt) {
    const { G, car, hud } = this; this.top.speed = Math.max(this.top.speed, car.speed); if (G.time > 5) this._record('speed', Math.round(this.top.speed * 3.6), 60);
    if (this.pot) { const busy = (G.slide && !G.slide.off && G.slide.paid) || !car.grounded; if (!busy) this.wait -= dt; if (this.wait <= 0) this.bank(); else hud.chain({ pts: Math.round(this.pot / 10) * 10, x: this.x, k: sat(this.wait / this.hold), what: this.what }); }
    if ((this.warm += dt) > 5) { this.warm = 0; this.store(); }
    if (this.clock) this._tick(dt); hud.score(this.total, Math.max(this.bestScore, this.total));
  }
  _tick(dt) {
    const { car, hud, audio, props, land } = this;
    if (!this.next) { this.from = 0; this.next = spot(land.road, Math.max(84, car.s) - 20, this.every); props.checks = [this.next]; }
    if (car.s > this.next && Math.abs(car.lat || 0) < 14 && !this.over) {
      this.n++; const a = this.next; this.next = spot(land.road, a, this.every); props.checks = [a, this.next]; const t = Math.round(this._allow(a, this.next)); this.given = t; this.box.note('checkpoint', { n: this.n, left: +this.left.toFixed(1), add: t }); this.left += t; this.tens = this.left < 11; hud.pop(`Checkpoint ${this.n}`, `+${t} s`, 2.2); hud.clockPlus(t);
      for (const [r, at] of [[1, 0], [1.26, 0.1], [1.498, 0.2]]) audio.play('bell', 0.2, { rate: r, at, rev: 0.25 }); if (this.G.time - this.G.said > 1.5 && audio.say(['ck' + (1 + (this.n % 2))])) this.G.said = this.G.time;
    }
    if (this.over) return; this.left -= dt; if (this.left < 10.5 && !this.tens) { this.tens = true; audio.say(['ten'], true); } else if (this.left > 12) this.tens = false;
    const c = Math.ceil(this.left); if (this.left < 10 && c !== this.lastBeep && c > 0) audio.play('bell', c < 4 ? 0.24 : 0.15, { rate: c < 4 ? 1.335 : 1, rev: 0.05 }); this.lastBeep = c;
    if (this.left <= 0) { this.left = 0; this.over = true; this.box.note('time up', { n: this.n, total: this.total, pot: Math.round(this.pot * this.x), away: Math.round(this.next - car.s) }); for (const [r, at] of [[0.749, 0], [0.749, 0.16], [0.5, 0.34]]) audio.play('bell', 0.3, { rate: r, at, rev: 0.4 }); audio.say(['up'], true); hud.count('Time’s up'); setTimeout(() => hud.count(''), 1700); }
    hud.clock(this.left, this.over ? null : Math.max(0, this.next - car.s));
  }
  /** Nothing more will happen: bank what is left and write it all down. */
  close() { this.bank(); this._best(); this.store(); }
}
void lerp;
