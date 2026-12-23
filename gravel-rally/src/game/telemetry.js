// The black box: notes how a drive goes, so that the game can be tuned to the person playing it.
// It works only on the player's own computer, where the game's own little server (serve.mjs) keeps it in telemetry/.
// Anywhere else, the public site included, it asks for nothing, sends nothing and shows nothing. tools/drives.mjs reads what it wrote.
const $ = (i) => document.getElementById(i), r1 = (v) => Math.round(v * 10) / 10, r2 = (v) => Math.round(v * 100) / 100, HERE = /^(localhost|127\.0\.0\.1|\[::1\])$/;

/** What one row holds, ten times a second. t: seconds driven. s: metres along the road. lat: metres off its middle, and hw: half its width. bend: 1000/radius, + to the side lat grows.
 *  slide: degrees. held: keys down (1 left, 2 right, 4 gas, 8 brake, 16 handbrake). up: 100 upright, -100 on the roof. ms, worst: mean and longest frame. sign: the brake sign is on. helped: how hard the game is braking for you, 0 to 1. */
export const COLS = ['t', 's', 'lat', 'hw', 'bend', 'grade', 'x', 'y', 'z', 'head', 'kmh', 'slide', 'steer', 'gas', 'brake', 'hand', 'held', 'rpm', 'gear', 'wheels', 'surf', 'water', 'splash', 'up', 'broken', 'ms', 'worst', 'sign', 'helped'];

export class BlackBox {
  /** o: { G, car, land, input, keys, hud, fx, info() } where info() tells the settings as they are now. */
  constructor(o) {
    Object.assign(this, o); this.found = false; this.wanted = true; this.id = null; this.out = []; this.rows = []; this.queue = []; this.was = 'title'; this.told = false; this.hinted = '';
    const { hud } = this, pop = hud.pop.bind(hud), hint = hud.hint.bind(hud); hud.pop = (a, b = '', c) => { this.note('said', { text: a, more: b }); pop(a, b, c); }; hud.hint = (t) => { if (t && t !== this.hinted) this.note('hint', { text: t }); this.hinted = t; hint(t); };
    addEventListener('keydown', (e) => { if (!this.id || e.repeat || this.G.state !== 'drive' || this.keys.by.has(e.code) || (e.code !== 'Digit1' && e.code !== 'Digit2')) return; const fun = e.code === 'Digit1'; this.note('mark', { fun }); hud.pop('Noted', fun ? 'That was fun' : 'That was not fun'); this._send(); });
    addEventListener('pagehide', () => this.end('page closed', true)); document.addEventListener('visibilitychange', () => { if (document.hidden) this._send(true); });
    for (const b of document.querySelectorAll('#rate-b button')) b.onclick = () => { this._press(b); this.note('rating', { v: +b.dataset.v, text: b.textContent }); $('rate-s').textContent = 'Saved'; this._send(); };
    $('rate-w').onchange = (e) => { const t = e.target.value.trim(); if (!t) return; this.note('words', { text: t }); $('rate-s').textContent = 'Saved'; this._send(); }; $('rate-w').onkeydown = (e) => { if (e.key === 'Enter') e.target.blur(); };
  }
  _press(b) { for (const q of document.querySelectorAll('#rate-b button')) q.setAttribute('aria-pressed', q === b); }

  /** Is this the player's own computer, with someone to write things down? Robots are not worth listening to, except when they test this. */
  async find() {
    if (!HERE.test(location.hostname) || (navigator.webdriver && !/[?&]telemetry=test/.test(location.search))) return;
    try { const r = await fetch('telemetry', { cache: 'no-store' }), j = r.ok ? await r.json() : null; if (j && j.ok) { this.found = true; this.build = j.build; $('l-box').hidden = false; } } catch { /* nobody there */ }
  }
  want(v) { this.wanted = v; if (!v) this.end('switched off'); }

  note(type, more = {}) { if (!this.id) return; this._rows(); this.out.push(JSON.stringify({ type, t: r1(this.t), s: Math.round(this.s), ...more })); }

  start() {
    this.end('new drive'); if (!this.found || !this.wanted) return; const d = new Date(), p = (n) => String(n).padStart(2, '0'), i = this.set = this.info();
    this.id = `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}_${p(d.getHours())}-${p(d.getMinutes())}-${p(d.getSeconds())}_${i.car}-${i.mode}`; this.t = 0; this.s = this.car.s; this.dist = 0; this.top = 0; this.next = 0; this.check = 1; this.sent = performance.now(); this._acc();
    this.out = [JSON.stringify({ type: 'start', at: d.toISOString(), build: this.build, set: i, handling: { mode: this.car.mode, help: this.car.spec.help, level: this.car.level, engine: this.car.eng }, cols: COLS })]; this.rows = [];
  }
  end(why, leaving = false) { if (!this.id) return; this.note('end', { why, km: r2(this.dist / 1000), top: Math.round(this.top * 3.6) }); this._send(leaving); this.id = null; }
  _acc() { this.f = { n: 0, ms: 0, worst: 0, hand: 0, splash: 0, water: 0 }; }

  /** Every frame, whatever is on the screen. */
  frame(real) {
    const { G } = this, now = performance.now();
    if (G.state !== this.was) {
      const secs = r1((now - (this.since || now)) / 1000), from = this.was; this.was = G.state; this.since = now; if (G.state === 'count' && from !== 'pause') this.start(); else if (this.id && G.state === 'title') this.end('menu'); else this.note('screen', { from, to: G.state, secs });
      if (G.state === 'look') { $('rate').hidden = !this.id; $('rate-w').value = ''; $('rate-s').textContent = ''; this._press(null); } this._acc();
    }
    if (!this.id) return; if (G.state !== 'drive') { if (now - this.sent > 5000) this._send(); return; }
    const c = this.car, F = this.f, i = c.input, L = this.fx.level; this.t = G.time; this.s = c.s; this.dist = G.dist; this.top = Math.max(this.top, c.speed); F.n++; F.ms += real; F.worst = Math.max(F.worst, real); F.hand = Math.max(F.hand, i.hand); F.splash = Math.max(F.splash, L.burst, L.water); for (const w of c.wheels) F.water = Math.max(F.water, w.depth);
    for (const e of c.events) if (e.type === 'jump' && e.air > 0.25) this.note('jump', { air: r2(e.air), kmh: Math.round(c.speed * 3.6) });
    if (G.time >= this.check) { this.check = G.time + 1; this._changed(); if (!this.told && G.time > 9 && !(G.stuck > 0) && !this.keys.by.has('Digit1') && !this.keys.by.has('Digit2')) { this.told = true; this.hud.hint('Press 1 when it is fun, 2 when it is not'); G.hintT = 6; } }
    if (G.time < this.next) return; this.next = Math.max(this.next + 0.1, G.time + 0.05);
    const p = this.land.road.pt(c.s), q = this.land.road.corners.find((k) => c.s > k.s - 8 && c.s < k.end + 8), w = c.wheels[2];
    this.rows.push([r2(G.time), Math.round(c.s), r1(c.lat || 0), r1(p.hw), r1(p.k * 1000), q ? q.grade : 0, r1(c.pos.x), r1(c.pos.y), r1(c.pos.z), Math.round(Math.atan2(c.Z.x, c.Z.z) * 57.3), Math.round(c.speed * 3.6), Math.round(c.beta * 57.3), r2(i.steer), r2(i.throttle), r2(i.brake), r1(F.hand), this.input.held || 0, Math.round(c.rpm), c.gear, c.grounded, w.white ? 'snow' : w.surf, r2(F.water), r2(F.splash), Math.round(c.Y.y * 100), r2(c.damage.total), r1((F.ms / F.n) * 1000), Math.round(F.worst * 1000), this.hud.brOn ? 1 : 0, r2((c.g && c.g.brake) || 0)]); this._acc();
    if (now - this.sent > 5000) this._send();
  }
  /** Settings changed on the way say a good deal about what was wanted. */
  _changed() { const n = this.info(), ch = {}; for (const k in n) if (JSON.stringify(n[k]) !== JSON.stringify(this.set[k])) ch[k] = [this.set[k], n[k]]; if (Object.keys(ch).length) { this.set = n; this.note('change', { set: ch }); } }

  _rows() { if (this.rows.length) { this.out.push(JSON.stringify({ type: 'rows', rows: this.rows })); this.rows = []; } }
  /** Off it goes, a few lines at a time and in order. What does not arrive is tried again with the next lot. */
  _send(leaving = false) {
    this._rows(); this.sent = performance.now(); if (this.id && this.out.length) { this.queue.push({ url: `telemetry/${this.id}`, body: this.out.join('\n') + '\n' }); this.out = []; }
    if (leaving) this.queue = this.queue.filter((e) => e.flying || !navigator.sendBeacon(e.url, e.body)); this._post();
  }
  async _post() {
    const e = this.queue[0]; if (!e || e.flying) return; e.flying = true; let ok = false; try { const r = await fetch(e.url, { method: 'POST', body: e.body, keepalive: e.body.length < 6e4 }); ok = r.ok || r.status < 500; } catch { /* the server is gone, perhaps not for long */ }
    e.flying = false; if (ok) { this.queue.shift(); this._post(); } else if (this.queue.length > 200) this.queue.length = 200;
  }
}
