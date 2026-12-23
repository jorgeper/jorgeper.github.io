// "Look how your car ended up": walk round the car at the end of a run, with the tally of what it went through.
import { clamp, damp, lerp } from '../core/util.js';
const $ = (i) => document.getElementById(i), n0 = (v) => Math.round(v).toLocaleString('en-US');

/** Where to stand for a good look at each part: angle from the nose, distance, height, where to look (up, forward), lens. */
const SPOTS = { front: [0.66, 5.9, 0.75, 0.0, 0.1, 34], nose: [0.10, 3.5, 0.30, 0.0, 1.0, 34], glass: [0.40, 3.3, 1.15, 0.42, 0.4, 32], side: [1.571, 6.4, 0.45, 0.0, 0, 34], back: [2.55, 5.9, 0.8, 0.05, -0.1, 34], top: [0.75, 5.4, 4.0, 0.0, 0.1, 34] };

export class Parade {
  constructor(o) {
    Object.assign(this, o); this.moved = 0; const v = $('view'); let p = null;
    v.addEventListener('pointerdown', (e) => { if (!this.on) return; p = [e.clientX, e.clientY]; v.setPointerCapture(e.pointerId); }); v.addEventListener('pointerup', () => { p = null; }); v.addEventListener('pointercancel', () => { p = null; });
    v.addEventListener('pointermove', (e) => { if (!this.on || !p) return; const T = this.to; T.a -= (e.clientX - p[0]) * 0.006; T.h = clamp(T.h + (e.clientY - p[1]) * 0.012, -0.1, 4.2); p = [e.clientX, e.clientY]; this.spin = 0; this._press(null); });
    v.addEventListener('wheel', (e) => { if (!this.on) return; this.to.r = clamp(this.to.r * (1 + Math.sign(e.deltaY) * 0.09), 2.1, 11); this.spin = 0; this._press(null); }, { passive: true });
    for (const b of document.querySelectorAll('#look-at button')) b.onclick = () => this.go(b.dataset.at); $('look-photo').onclick = () => { this.photo = true; };
  }
  get on() { return this.G.state === 'look'; }
  _press(k) { for (const b of document.querySelectorAll('#look-at button')) b.setAttribute('aria-pressed', b.dataset.at === k); }
  go(k) { const S = SPOTS[k], h = this.heading; this.spin = 0; let a = h + S[0] * this.side; const c = this.to.a; a += Math.round((c - a) / 6.2832) * 6.2832; Object.assign(this.to, { a, r: S[1], h: S[2], ly: S[3], lz: S[4], fov: S[5] }); this._press(k); }

  open(last) {
    const { rig, car } = this; this.heading = Math.atan2(car.Z.x, car.Z.z); this.side = this.better(); this.rig.wreck = null; this.to = { a: this.heading, r: 5, h: 0.6, ly: 0, lz: 0, fov: 34 }; this.go('front'); this.spin = 0.10; this.now = { ...this.to, a: this.to.a + 0.9 * this.side, r: 8.5, h: 1.8 }; this._put(); rig.snap = true; this.photo = false; this.tally(last); $('look').hidden = false; document.body.classList.add('looking');
  }
  close() { $('look').hidden = true; document.body.classList.remove('looking'); this.rig.orbit = null; this.rig.snap = true; }
  tick(dt) { if (this.spin) this.to.a += this.spin * dt * this.side; const k = damp(5, dt); let d = 0; for (const n in this.to) { const v = lerp(this.now[n], this.to[n], k); d += Math.abs(v - this.now[n]); this.now[n] = v; } if (d < 4e-4) Object.assign(this.now, this.to); this.moving = d >= 4e-4; this._put(); }
  /** The card covers the left of the picture, so the car stands in the middle of what is left. */
  _put() { const n = this.now, W = innerWidth, wide = W > 900, fov = wide ? n.fov : n.fov * 1.35, card = wide ? (448 + Math.min(48, W * 0.03)) / W : 0; this.rig.orbit = { a: n.a, spin: 0, r: n.r, h: n.h, ly: n.ly + (wide ? 0 : -0.35), lz: n.lz, fov, shift: -card * 0.92 * n.r * Math.tan((fov * Math.PI) / 360) * (W / innerHeight) }; }

  /** The numbers, and one line that sums it all up. */
  tally(last) {
    const { G, crash, car, cake, model } = this, C = crash.count, S = G.stats, t = cake.t, kg = (t[0] + t[1] + t[2] + t[3]) * 6.5 + (t[4] + t[5] + t[6]) * 5 + t[7] * 9, snow = cake.col[2] > cake.col[0], rows = [], add = (v, n, m = '') => rows.push([v, n, m]), many = (n, a, b) => `${n0(n)} ${n === 1 ? a : b}`;
    const P = this.pts, B = P.best, T = P.top, mark = (k, unit = '') => (P.fresh.has(k) ? 'your best yet' : B[k] ? `best ${n0(B[k])}${unit}` : '');
    if (T.chain) add(n0(T.chain), 'best chain', mark('chain')); if (T.slide > 24) add(`${n0(T.slide)} m`, `longest slide, up to ${S.deg}°`, mark('slide', ' m')); if (T.jump > 5) add(`${n0(T.jump)} m`, 'longest jump', mark('jump', ' m')); add(`${n0(S.top * 3.6)} km/h`, 'top speed', mark('speed'));
    add(`${(G.dist / 1000).toFixed(1)} km`, P.clock && P.n ? `driven, ${many(P.n, 'checkpoint', 'checkpoints')}` : 'driven'); if (S.close < 99) add(`${n0(Math.max(1, S.close * 100))} cm`, 'closest tree you missed');
    if (S.bugs >= 1) add(n0(S.bugs), Math.round(S.bugs) === 1 ? 'insect on the front' : 'insects on the front'); if (kg > 1) add(`${n0(kg)} kg`, snow ? 'of snow and ice on board' : 'of mud on board'); if (C.hits) add(`${n0(C.worst * 3.6)} km/h`, `hardest of ${many(C.hits, 'knock', 'knocks')}`); if (C.lamps + C.glass) add(n0(C.lamps + C.glass), 'lamps and windows broken'); if (C.parts) add(n0(C.parts), C.parts === 1 ? 'part left in the woods' : 'parts left in the woods');
    const d = car.damage.total, line = C.parts > 5 || d > 0.85 ? 'Somehow it still drives' : d > 0.5 ? 'The body shop will want a word' : d > 0.2 ? 'It has character now' : kg > 22 ? (snow ? 'There is a car under that snow' : 'There is a car under that mud') : S.bugs > 90 ? 'Not a scratch, but think of the insects' : kg > 8 ? 'Not a scratch. It does need a wash' : 'Not a scratch on it';
    const kind = P.clock ? 'score' : 'free', best = B[kind] || 0, won = P.fresh.has(kind) && P.total >= best, box = $('look-score'); box.hidden = !P.total && !P.over; box.firstElementChild.textContent = n0(P.total + (last ? 0 : P.pot * P.x)); { const s = box.lastElementChild; s.className = won ? 'new' : ''; s.textContent = won ? 'points, your best yet' : best > P.total ? `points, best ${n0(best)}` : 'points'; }
    const short = P.over ? Math.max(0, P.next - this.car.s) : 0; $('look-h').textContent = P.over ? 'Time’s up' : last ? 'Look how your car ended up' : 'Your car right now'; $('look-line').textContent = P.over && short < 250 ? `Only ${n0(Math.max(10, Math.round(short / 10) * 10))} m from the next checkpoint. ${line}.` : `${line}.`; $('look-again').hidden = !last; const L = $('look-list'); L.replaceChildren(...rows.map(([v, n, m]) => { const r = document.createElement('div'), a = document.createElement('dt'), b = document.createElement('dd'); a.textContent = v; b.textContent = n; if (m) { const s = document.createElement('span'); s.textContent = `, ${m}`; if (m === 'your best yet') s.className = 'new'; b.append(s); } r.append(a, b); return r; })); $('look-back').hidden = last; void model;
  }
}
