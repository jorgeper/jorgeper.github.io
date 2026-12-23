// The weather and the time of day as they are this moment. Holds what was chosen, drifts to something else
// now and then when asked to, and adds what the place does to the light. Everything that depends on the sky reads `now`.
import * as THREE from 'three';
import { U } from './shared.js';
import { conditions, blend } from './conditions.js';
import { ORDER } from '../world/places.js';
import { clamp, damp, lerp, sat, smoothstep } from '../core/util.js';

const R = Math.random, mix3 = (a, b, k) => [lerp(a[0], b[0], k), lerp(a[1], b[1], k), lerp(a[2], b[2], k)], mul3 = (a, b, k) => [a[0] * lerp(1, b[0], k), a[1] * lerp(1, b[1], k), a[2] * lerp(1, b[2], k)];

export class Weather {
  constructor(land) { this.land = land; this.change = 0; this.heavy = 0.5; this.P = new Float32Array([1, 0, 0, 0]); this.hold = 60; this.blow = 0.5; this.gust = 0; this.lull = 6; this.gT = 0; this.puff = 0; this.mist = 0.4; }

  /** Told where a run begins, before anything is chosen for it. */
  begin(place) { ORDER.forEach((k, i) => { this.P[i] = k === place ? 1 : 0; }); }
  /** What falls has to suit the place: it does not snow in the desert, and on the pass it is too cold for rain. */
  fit(weather, P = this.P) { return weather === 'snow' && P[3] > 0.1 ? 'dry' : weather === 'rain' && P[2] > 0.5 ? 'snow' : weather; }
  /** Coming to a place where this weather makes no sense, it turns; and turns back afterwards if it was chosen to stay. */
  _suit() {
    const go = this.b || this.a, c = this.a; let to = this.fit(go.weather); if (to === go.weather && this.change === 0 && !this.b) to = this.fit(this.weather);
    if (to === go.weather) return; const n = conditions(go.time, to, go.heavy);
    if (this.snap) { this.a = n; this.b = null; this.t = 0; } else if (!this.b) { this.b = n; this.t = 0; this.dur = 9; }
    else if (this.fit(c.weather) === c.weather && c.night === go.night) { this.a = this.b; this.b = c; this.t = 1 - this.t; this.dur = 9; } else this.dur = Math.min(this.dur, 4);
  }

  /** Choose: takes effect at once. */
  set(time, weather, heavy = this.heavy) {
    this.time = time; this.weather = weather; this.heavy = heavy; this.a = conditions(time, this.fit(weather), heavy); this.b = null; this.t = 0; this.snap = true; this._wait(); return this.a;
  }
  /** change: 0 never, 1 all the time. */
  setChange(v) { if (v !== this.change) { this.change = v; this._wait(); } }
  _wait() { this.hold = lerp(170, 20, Math.sqrt(this.change)) * (0.7 + 0.6 * R()); }

  /** Something near to what there is now: one thing changes at a time, so that you can see it coming. */
  _next() {
    const c = this.a, des = this.P[3] > 0.5, pass = this.P[2] > 0.5; let { time, weather } = c, h = clamp(this.heavy + (R() - 0.45) * 0.7, 0.08, 1);
    if (R() < 0.36) time = time === 'evening' ? (R() < 0.55 ? 'night' : 'day') : 'evening';
    else if (weather === 'dry') weather = des ? (R() < 0.6 ? 'rain' : 'dry') : pass ? 'snow' : R() < 0.55 ? 'rain' : 'snow';
    else if (R() < 0.6 || des) weather = 'dry'; else if (R() < 0.6) h = clamp(c.heavy + (c.heavy > 0.5 ? -0.5 : 0.5), 0.05, 1); else weather = weather === 'rain' ? 'snow' : 'rain';
    if (time === c.time && weather === c.weather && weather === 'dry') time = time === 'evening' ? 'day' : 'evening';
    return conditions(time, this.fit(weather), h);
  }

  /** Wind comes in gusts: up fast, away slowly. blow: 0 still air, 0.5 a fresh day, 1 a storm. */
  _wind(m, dt) {
    if ((this.lull -= dt) < 0) { if (this.puff) { this.puff = 0; this.lull = lerp(22, 6, this.blow) * (0.6 + 0.8 * R()); } else { this.puff = 0.65 + 0.35 * R(); this.lull = lerp(3.5, 8, this.blow) * (0.7 + 0.6 * R()); } }
    this.gT += dt; this.gust += (this.puff - this.gust) * damp(this.puff > this.gust ? 0.9 : 0.4, Math.max(dt, 1e-4)); if (this.snap) this.gust = 0.25; if (this.tape) this.gust = this.tape.gust;
    const des = this.P[3], g = this.gust * (0.85 + 0.15 * Math.sin(this.gT * 2.3) * Math.sin(this.gT * 0.9)), b = this.blow; m.wind = m.wind * 2 * b * (1 + 1.3 * g) + des * b * 0.75 * (0.35 + g);
    const W = m.wind, dry = 1 - sat(m.rain * 3), B = U.uBlow.value, sn = this._lies(), sand = des * dry * smoothstep(0.35, 1.9, W);
    B.x = sand; B.y = sn * dry * smoothstep(0.4, 2.1, W) * (1 - 0.6 * des); B.w = lerp(0.45, 1.9, sat(W / 3)); B.z = Math.max(B.x, B.y * 0.75); m.density *= 1 + des * dry * smoothstep(0.9, 3.6, W) * 2.2; m.haze *= 1 + 0.35 * sand;
    // Mist gathers in the cool of the evening and lies low until the wind takes it.
    const T = { evening: 1, night: 0.8, day: 0.5 }, tm = this.b ? lerp(T[this.a.time], T[this.b.time], this.t) : T[this.a.time], mi = m.mist = 2 * this.mist * tm * (1 - 0.88 * des) * (1 - 0.35 * this.P[2]) * (1 - 0.4 * sat(W / 3)); U.uMist.value.set(mi, lerp(1.5, 4.2, sat(mi / 2)), 0, 0); m.density *= 1 + 0.45 * mi; m.haze *= 1 + 0.8 * mi;
    U.uWind.value.set(1, 0.4).multiplyScalar(clamp(0.6 + 0.7 * W, 0.6, 2.4)); U.uGT.value += Math.min(dt, 0.1) * W;
  }

  update(dt, s) {
    const p2 = this.P[2], p3 = this.P[3]; this.land.tour.at(U.uCarPos.value.x + U.uOrigin.value.x, U.uCarPos.value.z + U.uOrigin.value.z, this.P);
    if (Math.abs(this.P[2] - p2) + Math.abs(this.P[3] - p3) > 0.4) this.snap = true;      // put down somewhere else altogether
    if (!this.tape) this._suit();
    const tape = this.tape; if (tape) { if (this.b && dt > 0) this.t = Math.min(1, this.t + dt / this.dur); }        // a replay: what happened, happens
    else if ((this.change > 0 || this.b) && dt > 0) {
      if (this.b) { this.t += dt / this.dur; if (this.t >= 1) { this.a = this.b; this.b = null; this.t = 0; this._wait(); this.turned = true; } }
      else if ((this.hold -= dt) < 0) { this.b = this._next(); this.t = 0; this.dur = lerp(42, 15, this.change) * (this.b.night !== this.a.night ? 1.3 : 1); }
    }
    const m = this.now = this._place(this.b ? blend(this.a, this.b, smoothstep(0, 1, this.t)) : { ...this.a, skyB: null, mix: 0 });
    this._wind(m, dt);
    // What is on the ground follows slowly: puddles fill, snow builds up, and both take their time to go.
    const live = this.land.live, wet = m.rain > 0.02 ? 0.55 + 0.45 * sat(m.rain) : 0, flood = 0.04 * sat((m.rain - 0.25) / 1.1), k = this.snap;
    live.wet = k ? wet : live.wet + clamp(wet - live.wet, -dt / 45, dt / 14); live.flood = k ? flood : live.flood + clamp(flood - live.flood, -dt * 0.0006, dt * 0.0011);
    const cover = this.b || this.change > 0 ? 1 : m.snow > 0 ? 0.62 + 0.38 * sat(m.fall3 * 2) : 0;
    live.snow = k ? (this.a.snow ? cover : 0) : clamp(live.snow + dt * (m.fall3 > 0.03 ? (0.012 + 0.030 * m.fall3) * (cover > live.snow ? 1 : -1) : -(0.012 + 0.03 * sat(m.rain))), 0, 1);
    live.fresh = k ? 0 : clamp(live.fresh + dt * (m.fall3 > 0.4 ? 0.007 * m.fall3 : -0.004 - 0.02 * sat(m.rain)), 0, 1);   // new snow lying loose on top
    if (tape) for (const k of ['snow', 'wet', 'flood', 'fresh']) live[k] = tape[k];
    U.uWet.value = live.wet; U.uSnow.value = live.snow; U.uFlood.value = live.flood; U.uRain.value = m.rain; U.uFall.value = m.fall3; U.uGust.value = m.wind; const o = U.uOrigin.value, ct = U.uTime.value; U.uCloud.value.set(((o.x * 0.0052 + ct * 0.0126 + U.uGT.value * 0.021) % 4096), ((o.z * 0.0052 + ct * 0.011) % 4096), m.cloud); U.uHeat.value = m.heat * this.P[3]; this.snap = false;
    this.snowHere = this._lies();
    return m;
  }
  /** Snow on the ground right here. The same sum as snowAt() in shared.js. */
  _lies() { return Math.max(this.land.live.snow * (1 - smoothstep(0.18, 0.5, this.P[3])), smoothstep(0.30, 0.64, this.P[2])); }

  /** Red dust and a harder sun in the desert, thin cold air on the pass, gold in the autumn woods. */
  _place(m) {
    const [, aut, pass, des] = this.P, n = m.night, d = 1 - 0.75 * n, sn = this._lies(); m.P = this.P;
    if (des > 0) { m.fall3 *= 1 - smoothstep(0.12, 0.45, des); const c = m.rain > 0.1 ? 0.35 : 1; m.fog = mul3(m.fog, [1.10, 0.92, 0.76], des * d * c); m.fogSun = mul3(m.fogSun, [0.95, 0.82, 0.70], des * d); m.density *= lerp(1, 0.9, des); m.power *= lerp(1, 1.08, des); m.ground = mix3(m.ground, mul3([0.40, 0.19, 0.10], [0.05, 0.06, 0.09], n), des); m.tint = mul3(m.tint, [1.04, 0.98, 0.95], des * d); }
    if (aut > 0) { m.fog = mul3(m.fog, [1.12, 0.98, 0.82], aut * d); m.fogSun = mul3(m.fogSun, [1.12, 0.96, 0.8], aut); m.ground = mix3(m.ground, mul3([0.24, 0.14, 0.06], [0.05, 0.06, 0.1], n), aut * 0.7); m.density *= lerp(1, 1.12, aut); }
    if (pass > 0) { m.fog = mul3(m.fog, [0.94, 1.0, 1.10], pass); m.density *= lerp(1, 0.75, pass); }
    if (sn > 0) m.ground = mix3(m.ground, n > 0.5 ? [0.026, 0.033, 0.046] : mul3([0.50, 0.53, 0.60], [0.7, 0.62, 0.6], m.time === 'evening' ? 1 : 0), sn);
    return m;
  }
}
