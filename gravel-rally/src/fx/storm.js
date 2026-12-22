// Thunderstorms: now and then the whole valley lights up, and the thunder arrives when it should.
import { sat } from '../core/util.js';
const calm = typeof matchMedia === 'function' && matchMedia('(prefers-reduced-motion:reduce)').matches;
export class Storm {
  constructor(sky, audio) { this.sky = sky; this.audio = audio; this.next = 6; this.t = 9; this.p = null; }
  update(dt, m, E) {
    const amount = calm ? 0 : m.storm * sat(E); if (amount <= 0) { if (this.p) { this.p = null; this.sky.flash(0); } return; }
    this.next -= dt;
    if (this.next < 0) { this.next = (9 + Math.random() * 20) / amount; this.t = 0; const d = 0.4 + Math.random() * 2.2; this.p = { again: 0.10 + Math.random() * 0.12, k: 1 / (0.7 + d * 0.55), second: Math.random() < 0.65 }; this.audio.thunder && this.audio.thunder(d, this.p.k); }
    if (!this.p) return; this.t += dt; const { again, k, second } = this.p; let v = Math.exp(-this.t * 13); if (second && this.t > again) v = Math.max(v, 0.8 * Math.exp(-(this.t - again) * 6)); v *= k;
    if (v < 0.01) { this.p = null; v = 0; } this.sky.flash(Math.min(1, v));
  }
}
