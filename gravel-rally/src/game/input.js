// Keyboard, gamepad and touch, all blended into the same four analogue controls.
import { clamp, sat } from '../core/util.js';
export class Input {
  constructor(keys) {
    this.keys = keys;
    this.k = new Set(); this.pressed = []; this.touch = { l: 0, r: 0, t: 0, b: 0, h: 0 }; this.steer = 0; this.thr = 0; this.brk = 0; this.pad = null; this.pb = []; this.usedTouch = false;
    const GAME = (c) => /^Arrow|^Space$|^Tab$|^Alt|^Slash$|^Quote$|^Backspace$|^F\d/.test(c) && (/^Arrow|^Space$/.test(c) || keys.by.has(c));
    addEventListener('keydown', (e) => { if (e.target.closest && e.target.closest('input,select,dialog')) return; if (GAME(e.code) && !(document.activeElement && document.activeElement.matches('button') && e.code === 'Space')) e.preventDefault(); if (!e.repeat) { this.k.add(e.code); const m = keys.meaning(e.code); if (m) this.pressed.push(m); } });
    addEventListener('keyup', (e) => this.k.delete(e.code)); addEventListener('blur', () => this.k.clear());
  }
  take() { const p = this.pressed; this.pressed = []; return p; }
  poll(dt, speed) {
    const M = this.keys.map, K = (a) => M[a].some((c) => c && this.k.has(c)), T = this.touch; let l = K('left') || T.l ? 1 : 0, r = K('right') || T.r ? 1 : 0, up = K('gas') || T.t ? 1 : 0, dn = K('brake') || T.b ? 1 : 0, hb = K('hand') || T.h ? 1 : 0; this.held = l + 2 * r + 4 * up + 8 * dn + 16 * hb;
    // Keys are on or off; ease them in so small taps give small corrections.
    const want = l - r, rate = want === 0 ? 7.5 : Math.sign(want) !== Math.sign(this.steer) && this.steer ? 11 : 4.6 - 1.4 * sat(speed / 45); this.steer += clamp(want - this.steer, -rate * dt, rate * dt); this.thr += clamp(up - this.thr, -10 * dt, 7 * dt); this.brk += clamp(dn - this.brk, -12 * dt, 6 * dt);
    let o = { steer: this.steer, throttle: this.thr, brake: this.brk, hand: hb };
    const pads = navigator.getGamepads ? navigator.getGamepads() : []; let p = null; for (const g of pads) if (g && g.connected && g.mapping === 'standard') { p = g; break; } this.pad = p;
    if (p) { const x = p.axes[0], a = Math.abs(x), d = a < 0.09 ? 0 : Math.sign(x) * ((a - 0.09) / 0.91) ** 1.45, B = (i) => (p.buttons[i] ? p.buttons[i].value : 0), was = this.pb, now = p.buttons.map((b) => b.pressed), hit = (i) => now[i] && !was[i]; if (Math.abs(d) > 0.01) o.steer = -d; if (B(7) > 0.03) o.throttle = Math.max(o.throttle, B(7)); if (B(6) > 0.03) o.brake = Math.max(o.brake, B(6)); if (B(0) > 0.5) o.hand = 1; for (const [i, c] of [[3, 'KeyC'], [1, 'KeyR'], [2, 'KeyF'], [5, 'KeyE'], [4, 'KeyQ'], [9, 'Escape'], [8, 'KeyR'], [0, 'PadA'], [14, 'ArrowLeft'], [15, 'ArrowRight']]) if (hit(i)) this.pressed.push(c); this.pb = now; }
    return o;
  }
  rumble(strong, weak, ms = 90) { const a = this.pad && this.pad.vibrationActuator; if (!a || (strong < 0.03 && weak < 0.03)) return; const n = performance.now(); if (n < (this.rt || 0) && strong < (this.rs || 0) + 0.15) return; this.rt = n + ms * 0.8; this.rs = strong; a.playEffect('dual-rumble', { duration: ms, strongMagnitude: sat(strong), weakMagnitude: sat(weak) }).catch(() => {}); }
}
