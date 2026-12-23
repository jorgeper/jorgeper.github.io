// A four-cylinder engine, simulated a sample at a time: each cylinder fires, its pulse travels down its own
// header pipe, meets the others at the collector, and rings through the exhaust. Intake breathes the other way.
// No imports: this file is loaded as an AudioWorklet and is also run offline in tests.
class Delay { constructor(n) { this.b = new Float32Array(n); this.n = n; this.i = 0; } write(v) { this.b[this.i] = v; this.i = (this.i + 1) % this.n; } read(d) { let p = this.i - 1 - d; while (p < 0) p += this.n; const a = p | 0, f = p - a, b = (a + 1) % this.n; return this.b[a] * (1 - f) + this.b[b] * f; } }
class LP { constructor() { this.y = 0; } p(x, k) { return (this.y += (x - this.y) * k); } }
class BQ { constructor() { this.x1 = this.x2 = this.y1 = this.y2 = 0; this.b0 = 1; this.b1 = this.b2 = this.a1 = this.a2 = 0; }
  peak(sr, f, q, db) { const A = Math.pow(10, db / 40), w = 2 * Math.PI * f / sr, al = Math.sin(w) / (2 * q), c = Math.cos(w), a0 = 1 + al / A; this.b0 = (1 + al * A) / a0; this.b1 = -2 * c / a0; this.b2 = (1 - al * A) / a0; this.a1 = -2 * c / a0; this.a2 = (1 - al / A) / a0; return this; }
  bp(sr, f, q) { const w = 2 * Math.PI * f / sr, al = Math.sin(w) / (2 * q), c = Math.cos(w), a0 = 1 + al; this.b0 = al / a0; this.b1 = 0; this.b2 = -al / a0; this.a1 = -2 * c / a0; this.a2 = (1 - al) / a0; return this; }
  hp(sr, f, q) { const w = 2 * Math.PI * f / sr, al = Math.sin(w) / (2 * q), c = Math.cos(w), a0 = 1 + al; this.b0 = (1 + c) / 2 / a0; this.b1 = -(1 + c) / a0; this.b2 = (1 + c) / 2 / a0; this.a1 = -2 * c / a0; this.a2 = (1 - al) / a0; return this; }
  p(x) { const y = this.b0 * x + this.b1 * this.x1 + this.b2 * this.x2 - this.a1 * this.y1 - this.a2 * this.y2; this.x2 = this.x1; this.x1 = x; this.y2 = this.y1; this.y1 = y; return y; } }

export class EngineDSP {
  constructor(sr, kind) {
    this.sr = sr; this.kind = kind; const w = this.w = kind === 'wrc';
    this.rpm = 1200; this.load = 0; this.thr = 0; this.boost = 0; this.cut = 0; this.gear = 0; this.speed = 0; this.dmg = 0; this.T = { rpm: 1200, load: 0, thr: 0, boost: 0, cut: 0, wheel: 0, dmg: 0, beef: 0 };   // beef: 0 as built, 0.8 the biggest engine
    this.ph = 0; this.order = [0, 2, 3, 1]; // firing order 1-3-4-2
    this.cyl = [0, 1, 2, 3].map((i) => ({ e: 1e9, amp: 0, len: 1 + (w ? 0.05 : 0.085) * [0.4, -0.9, 0.9, -0.5][i], d: new Delay(2048), r: 0, lp: new LP(), in: 0 }));
    this.col = new Delay(4096); this.colR = 0; this.clp = new LP(); this.tail = new Delay(4096); this.tlp = new LP(); this.dc = new BQ().hp(sr, 32, 0.7);
    this.body = [new BQ().peak(sr, w ? 105 : 128, 1.1, w ? 7 : 6), new BQ().peak(sr, w ? 265 : 410, 1.2, w ? 5 : 7), new BQ().peak(sr, w ? 720 : 980, 1.3, w ? 3 : 6), new BQ().peak(sr, w ? 2300 : 2700, 0.9, w ? 1 : 5)];
    this.inD = new Delay(2048); this.inR = 0; this.inB = [new BQ().bp(sr, w ? 230 : 340, 1.6), new BQ().bp(sr, w ? 620 : 840, 2.2), new BQ().bp(sr, w ? 1500 : 1750, 2.0)]; this.ilp = new LP();
    this.n1 = new LP(); this.n2 = new LP(); this.wh = 0; this.gp = 0; this.gp2 = 0; this.tp = 0; this.tw = 0; this.pop = []; this.popT = 0; this.valve = 0; this.vb = new BQ().bp(sr, 4300, 3); this.tb = new BQ().bp(sr, 3800, 1.2); this.bov = 0; this.bb = new BQ().bp(sr, 2600, 0.8); this.seed = 1; this.lim = 0; this.alT = 0; this.g = 0; this.lastThr = 0; this.idle = 0; this.mech = new BQ().bp(sr, 2100, 1.4);
  }
  set(p) { Object.assign(this.T, p); }
  rnd() { this.seed = (this.seed * 16807) % 2147483647; return this.seed / 1073741824 - 1; }
  /** Fill three buffers: exhaust (behind), intake/engine (ahead), transmission. */
  render(ex, inn, tr) {
    const sr = this.sr, T = this.T, w = this.w, N = ex.length, k = 1 - Math.exp(-1 / (sr * 0.012)), ks = 1 - Math.exp(-1 / (sr * 0.03));
    if (this.lastThr > 0.5 && T.thr < 0.25) { this.popT = 0.85; if (w && this.boost > 0.4) this.bov = 1; } this.lastThr = T.thr;
    for (let n = 0; n < N; n++) {
      this.rpm += (T.rpm - this.rpm) * k; this.load += (T.load - this.load) * k; this.thr += (T.thr - this.thr) * k; this.boost += (T.boost - this.boost) * ks; this.wh += (T.wheel - this.wh) * ks; this.dmg += (T.dmg - this.dmg) * ks;
      const rpm = Math.max(500, this.rpm), rv = rpm / (w ? 7200 : 9000), load = this.load, white = this.rnd(), dph = rpm / 60 / sr / 2; // cycles of 720 degrees
      const pp = this.ph; this.ph += dph; if (this.ph >= 1) { this.ph -= 1; }
      const q0 = Math.floor(pp * 4), q1 = Math.floor(this.ph * 4);
      if (q0 !== q1) { // a cylinder fires
        const c = this.cyl[this.order[q1 & 3]]; const jit = 1 + this.rnd() * (0.05 + 0.13 * (1 - load) * (1 - rv) + this.dmg * 0.45); const cut = T.cut > 0.5; c.e = 0; c.amp = cut ? 0.05 : (0.30 + 0.70 * load) * jit; if (this.dmg > 0.35 && this.rnd() > 1.6 - this.dmg) c.amp *= 0.1;
        // Unburnt fuel lights in the exhaust on the overrun.
        if (this.popT > 0 && this.rnd() > (w ? 0.05 : 0.45)) this.pop.push({ d: (0.002 + Math.abs(this.rnd()) * 0.012) * sr, a: (w ? 1.35 : 0.9) * (1 + 0.7 * T.beef) * (0.4 + Math.abs(this.rnd())) * Math.min(1, rv * 1.6), t: 0 });
        if (cut && this.rnd() > 0.1) this.pop.push({ d: 0.003 * sr, a: 1.15 * (0.5 + Math.abs(this.rnd())), t: 0 });
        this.valve = 1;
      }
      this.popT -= 1 / sr; let sum = 0; const eo = 0.0021 + 0.55 / rpm * 2; // exhaust pulse length: shorter at speed
      const hp = (w ? 0.46 : 0.72), base = (hp / 560) * sr; // header length in samples
      const back = this.colR;
      for (let i = 0; i < 4; i++) { const c = this.cyl[i]; const t = c.e / sr; c.e++; let p = 0; if (t < eo * 6) { const u = t / eo; p = c.amp * (u < 0.35 ? Math.sin(u / 0.35 * Math.PI * 0.5) : Math.exp(-(u - 0.35) * 1.35) * (1 + 0.16 * white * load)) - c.amp * 0.32 * Math.exp(-((u - 2.4) ** 2) * 1.2); }
        // Header pipe: closed at the valve, open at the collector.
        const L = base * c.len, out = c.d.read(L); c.d.write(p + c.r * 0.62); c.r = c.lp.p(-out * 0.52 + back * 0.22, 0.52); sum += out; }
      for (let i = this.pop.length - 1; i >= 0; i--) { const p = this.pop[i]; if (p.d > 0) { p.d--; continue; } const u = p.t++ / sr; sum += p.a * Math.exp(-u * 330) * (Math.sin(u * 2 * Math.PI * (150 - u * 4000)) * 0.9 + white * 0.9); if (u > 0.03) this.pop.splice(i, 1); }
      // Collector and tail pipe.
      const L1 = (w ? 1.15 : 0.82) / 520 * sr, o1 = this.col.read(L1); this.col.write(sum * 0.42 - o1 * (w ? 0.34 : 0.46)); this.colR = this.clp.p(o1, 0.3); const L2 = (w ? 1.9 : 1.35) / 500 * sr, o2 = this.tail.read(L2); this.tail.write(o1 + this.tlp.p(-o2, 0.42) * (w ? 0.40 : 0.50));
      let e = this.dc.p(o1 * 0.65 + o2 * 0.75); e += white * Math.abs(e) * 0.22 * (0.3 + rv); const drive = (1.6 + (2.6 + 1.7 * T.beef) * load + 1.4 * rv) * (w ? 0.9 : 1.15); e = Math.tanh(e * drive + 0.12) - 0.12; for (const b of this.body) e = b.p(e); e = Math.tanh(e * 0.62);
      ex[n] = e * (0.34 + 0.42 * load + 0.26 * rv + 0.85 * (1 - load) * Math.max(0, 1 - rv * 2.2));
      // Intake: throttle bodies gulping air; hard-edged and loud when the throttle is open.
      const suck = Math.sin(this.ph * 4 * 2 * Math.PI), s2 = Math.sin(this.ph * 2 * 2 * Math.PI + 0.7), th = this.thr; const tur = this.n1.p(white, 0.35); let a = (Math.max(0, suck) ** 1.6 - 0.3) * (0.35 + 0.65 * th) + s2 * 0.18 + tur * 0.5 * th * (0.3 + rv) * (0.4 + Math.max(0, suck)); const iL = (w ? 0.5 : 0.29) / 343 * sr, ir = this.inD.read(iL); this.inD.write(a - ir * 0.55); a = a * 0.5 + ir * 0.6; let iv = this.inB[0].p(a) * 1.5 + this.inB[1].p(a) * 1.6 + this.inB[2].p(a) * (0.7 + 1.1 * rv); iv = Math.tanh(iv * (1.2 + 3.2 * th)) * (0.12 + 0.88 * th) * (0.35 + 0.65 * rv);
      // Valve gear and chain clatter
      this.valve *= 1 - 260 / sr; const me = (this.vb.p(white * this.valve) * 0.75 + this.mech.p(white * (0.35 + 0.65 * Math.abs(Math.sin(this.ph * 8 * Math.PI)))) * 0.13) * (0.35 + 0.65 * rv); let f = iv * (w ? 0.38 : 0.85) + me * 0.42;
      if (w) { // turbo: whistle, hiss, and the flutter when the throttle shuts
        const ts = 0.25 + 0.75 * this.boost; this.tw += (ts - this.tw) * (1 / (sr * 0.12)); this.tp += (2600 + 6400 * this.tw) / sr; if (this.tp > 1) this.tp -= 1; f += Math.sin(this.tp * 6.2832) * 0.035 * this.tw * this.tw + this.tb.p(white) * 0.16 * this.tw * th; if (this.bov > 0.001) { this.bov *= 1 - 6.5 / sr; f += this.bb.p(white) * this.bov * 0.75 * (0.6 + 0.4 * Math.sign(Math.sin(this.bov * 95))); } }
      inn[n] = f;
      // Straight-cut gears sing with road speed, louder under load.
      const hz = this.wh; this.gp += hz * (w ? 27 : 23) / sr; if (this.gp > 1e4) this.gp -= 1e4; const g1 = Math.sin(this.gp * 6.2832 + 0.35 * Math.sin(this.gp * 6.2832 / (w ? 27 : 23))), g2 = Math.sin(this.gp * 12.5664 + 0.6), g3 = Math.sin(this.gp * 6.2832 * 1.413); const gl = Math.min(1, hz / 14) * (0.22 + 0.78 * Math.max(load, 0.25 * (1 - load))); tr[n] = (g1 * 0.5 + g2 * 0.24 + g3 * 0.2) * gl * (w ? 0.17 : 0.105) * (1 + 0.15 * white);
    }
  }
}
if (typeof registerProcessor !== 'undefined') registerProcessor('engine', class extends AudioWorkletProcessor {
  constructor(o) { super(); this.d = new EngineDSP(sampleRate, o.processorOptions.kind); this.port.onmessage = (e) => { if (e.data.kind) this.d = new EngineDSP(sampleRate, e.data.kind); else this.d.set(e.data); }; this.t = new Float32Array(128); }
  process(_, outs) { const [a, b, c] = outs; this.d.render(a[0], b[0], c[0]); return true; }
});
