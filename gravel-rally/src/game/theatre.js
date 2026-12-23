// Watching the drive again: play, pause, jump about, choose a camera, and go back to exactly where you left off.
import { clamp, sat } from '../core/util.js';
import { CAMS } from './director.js';

const $ = (i) => document.getElementById(i), clock = (t) => `${Math.floor(t / 60)}:${String(Math.floor(t % 60)).padStart(2, '0')}`;
const LEAD = 2.4;      // seconds played unseen before a jump lands, so that dust, ruts and mud are already there

export class Theatre {
  /** o: { G, car, tape, dir, rig, crash, props, fx, wind, cake, wx, model, pipe, audio, travel(s), roll(dt), leave(), cinema(on) } */
  constructor(o) {
    Object.assign(this, o); this.playing = false; this.t = 0; this.idle = 0; this.speed = 1; const el = $('tv-cam'); for (const k in CAMS) el.add(new Option(CAMS[k], k));
    el.onchange = () => { if (el.value === 'cockpit') this.inside.load(); this.dir.plan(el.value); this.dir.stale = true; el.blur(); }; $('tv-slow').onchange = (e) => { this.dir.slow = e.target.value; e.target.blur(); }; $('tv-cine').onchange = (e) => { this.cinema(e.target.checked); e.target.blur(); };
    $('tv-play').onclick = () => this.toggle(); $('tv-prev').onclick = () => this.jump(-1); $('tv-next').onclick = () => this.jump(1); $('tv-exit').onclick = () => this.close(); for (const b of document.querySelectorAll('#tv button')) b.addEventListener('pointerup', () => b.blur());
    const s = $('tv-t'); s.oninput = () => { this.drag = true; $('tv-time').textContent = `${clock(+s.value - this.tape.start)} / ${clock(this.tape.length - this.tape.start)}`; }; s.onchange = () => { this.drag = false; this.seek(+s.value); s.blur(); };
    for (const e of ['pointermove', 'pointerdown', 'keydown']) addEventListener(e, () => { this.idle = 0; });
  }
  get on() { return this.G.state === 'replay'; }
  get worth() { return this.tape.length - this.tape.start > 2; }

  open(from = this.tape.start) {
    const T = this.tape; if (!this.worth) return false; T.on = false; this.held = T.hold(); this.crash.replaying = true; this.G.state = 'replay'; this.G.slow = this.G.look = 0; this.rig.wreck = null; if ($('tv-cam').value === 'cockpit') this.inside.load(); this.dir.plan($('tv-cam').value); this.dir.slow = $('tv-slow').value; this.rig.tv = this.dir; this.dir.on = false; this.cinema($('tv-cine').checked);
    const s = $('tv-t'); s.min = T.start; s.max = T.length; const M = $('tv-marks'); M.replaceChildren(); for (const h of this.dir.stars) { const i = document.createElement('i'); i.className = h.type; i.style.left = `${((h.t - T.start) / (T.length - T.start)) * 100}%`; M.append(i); }
    $('tv').hidden = false; document.body.classList.add('watching'); this.playing = true; this.idle = 0; this.audio.fade(1); this.seek(from); return true;
  }
  close() {
    if (!this.on) return; const o = this.held; this.held = null; this.rig.tv = null; this.audio.slow = 1; this.cinema(false); $('tv').hidden = true; document.body.classList.remove('watching', 'idle'); this._wipe(); this.crash.quiet = this.crash.replaying = false; this.tape.back(o); this.travel(this.car.s); this._dirt(o.t); this.rig.snap = true; this.leave();
  }
  toggle() { if (this.t >= this.tape.length - 0.1) { this.playing = true; this.seek(this.tape.start); return; } this.playing = !this.playing; this._show(); }
  /** To the next or last good bit. */
  jump(d) { const S = this.dir.stars, t = this.t; let k; if (d > 0) k = S.find((h) => h.t - 1.6 > t + 0.3); else k = [...S].reverse().find((h) => h.t - 1.6 < t - 1.2); this.seek(k ? k.t - 1.6 : d > 0 ? Math.max(this.tape.start, this.tape.length - 3) : this.tape.start); }
  _wipe() { const { crash, fx, wind, car, props } = this; crash.restore(); props.clear(); fx.reset(); wind.clear(); car.ruts.clear(); car.events.length = 0; this.pipe.first = true; }
  _dirt(t) { const d = this.tape.dirtAt(t), S = this.model.S; this.cake.clear(); S.uDirt.value = S.uDust.value = 0; if (d) { this.cake.t.set(d.cake); this.cake.wet = d.wet; this.cake.col = d.col.slice(); this.cake._send(); S.uDirt.value = d.dirt; S.uDust.value = d.dust; S.uBugs.value = d.bugs || 0; } }

  seek(t) {
    const T = this.tape; t = clamp(t, T.start, T.length - 0.1); this._wipe(); const a = Math.max(T.start, t - LEAD); T.settle(a); this.wx.snap = true; T.pose(a); this._dirt(a); this.t = this.dir.t = a; this.to = t; this.dir.dt = this.dir.real = 0; this.dir.stale = true; this.rig.snap = true; this.travel(this.car.s); this._show();
  }
  _show() { $('tv-play').textContent = this.playing ? 'Pause' : 'Play'; $('tv-play').classList.toggle('go', !this.playing); }

  /** Before each frame. Returns how much of the drive goes by in it. */
  tick(real) {
    const T = this.tape, D = this.dir, q = this._r || (this._r = {}); this.idle += real; document.body.classList.toggle('idle', this.playing && this.idle > 2.6 && !this.drag);
    if (this.G.build) { q.run = false; q.dt = 0; D.t = this.t; D.dt = 0; D.real = 0; return q; }
    if (this.to !== undefined) { const to = this.to; this.to = undefined; while (this.t < to - 1e-4) { const h = Math.min(1 / 30, to - this.t), a = this.t; this.t += h; T.pose(this.t); T.play(a, this.t); this.crash.clock += h; this.roll(h); this.crash.hits.length = 0; this.car.events.length = 0; } this.fx.lens.clear(); this.pipe.first = true; D.stale = true; this.rig.snap = true; }
    let dt = 0; const rate = D.rate(this.t); this.rate = rate; if (this.playing) { dt = Math.min(real * rate, 0.1); const a = this.t; this.t = Math.min(T.length - 0.02, a + dt); dt = this.t - a; T.pose(this.t); T.play(a, this.t); this.crash.clock += dt; if (this.t >= T.length - 0.03) { this.playing = false; this.idle = 0; this._show(); } }
    this.audio.slow = clamp(rate, 0.2, 1) ** 0.55; D.t = this.t; D.dt = dt; D.real = this.playing ? real : 0; q.run = this.playing; q.dt = dt;
    if (!this.drag) { $('tv-t').value = this.t; const s = `${clock(this.t - T.start)} / ${clock(T.length - T.start)}`; if (s !== this._s) $('tv-time').textContent = this._s = s; } const n = (D.name || '') + (D.lens ? ', ' + D.lens : '') + (rate < 0.9 ? ' · slow motion' : ''); if (n !== this._n) $('tv-name').textContent = this._n = n; return q;
  }
  key(k) {
    if (k === 'Space' || k === 'PadA' || k === 'KeyP') this.toggle(); else if (k === 'Escape' || k === 'KeyV') this.close(); else if (k === 'ArrowLeft' || k === 'KeyA') this.seek(this.t - 5); else if (k === 'ArrowRight' || k === 'KeyD') this.seek(this.t + 5); else if (k === 'ArrowUp' || k === 'KeyW') this.jump(-1); else if (k === 'ArrowDown' || k === 'KeyS') this.jump(1);
    else if (k === 'KeyC') { const e = $('tv-cam'); e.selectedIndex = (e.selectedIndex + 1) % e.options.length; e.onchange(); } else if (k === 'KeyM') this.audio.mute(!this.audio.muted);
  }
}
void sat;
