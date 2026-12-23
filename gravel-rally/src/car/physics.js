// Rally car simulation: 6-DOF rigid body on four independent suspension struts, combined-slip
// tyres tuned for loose surfaces, and a full driveline (engine, clutch, dog box, LSD).
// Runs at a fixed 240 Hz and never touches the renderer.
import { clamp, lerp, sat, smoothstep, damp } from '../core/util.js';
import { ROADS } from '../world/road.js';
import { SURF, MODES, LEVELS, NO_LEVEL, ENGINES } from './specs.js';
import { Ruts, TYRE, SOIL, sinkage, compaction, bulldoze, looseness } from '../world/soil.js';

export const STEP = 1 / 240;
const G = 9.81;
const RPM = 60 / (2 * Math.PI);

const v3 = () => ({ x: 0, y: 0, z: 0 });
const dot = (a, b) => a.x * b.x + a.y * b.y + a.z * b.z;

// How a slide is drawn. go, home, swap: how briskly the tail goes out, comes back, and changes sides. big: how wide, times what was asked for.
// most: never further than this (radians). kp, kd, ki: how firmly the car is held to it. up: how fast a held key counts in full. fade: and wears off in a bend when let go.
const ARC = { go: 9.5, home: 4.5, swap: 6, big: 1.08, most: 0.9, kp: 60, kd: 14, ki: 150, up: 14, fade: 0.4 };
export class Car {
  constructor(spec, land) {
    this.land = land; this.ruts = new Ruts();
    this.setSpec(spec);
    this.pos = v3(); this.vel = v3(); this.w = v3();   // world position, velocity, angular velocity
    this.q = { x: 0, y: 0, z: 0, w: 1 };
    this.X = v3(); this.Y = v3(); this.Z = v3();        // body axes in the world
    this.prev = { pos: v3(), q: { x: 0, y: 0, z: 0, w: 1 } };
    this.input = { steer: 0, throttle: 0, brake: 0, hand: 0 };
    this.setMode('rally');
    this.bent = [0, 0, 0, 0]; this.flat = [0, 0, 0, 0];   // wheels knocked out of line, tyres gone down
    this.slide = 0.5;       // how keen the car is to go sideways, 0 to 1
    this.auto = true;
    this.s = 0;
    this.events = [];       // impacts, shifts, landings for sound and effects
    this.damage = { engine: 0, toe: 0, total: 0 };
    this._n = v3(); this._info = {};
    this.F = v3(); this.T = v3();
  }

  setSpec(spec) {
    this.spec = spec;
    const s = spec;
    const mk = (ax, side, i) => ({
      i, front: ax === s.front, side,
      x: (side * ax.track) / 2, z: ax.z, ax,
      steer: 0, w: 0, rot: 0, c: 0, cPrev: 0, contact: false,
      fz: 0, slip: 0, slipX: 0, slipY: 0, k: 0, a: 0, vx: 0, vy: 0, surf: 'gravel', depth: -1,
      px: 0, py: 0, pz: 0, L: 0, gf: 0, airT: 0, edge: 0, lat: 0, s: 0, mud: 0,
      sink: 0, rut: 0, fresh: 0, mx: 0, mz: 0,        // depth in the ground, rut met on the way in, newly cut depth
    });
    this.wheels = [mk(s.front, 1, 0), mk(s.front, -1, 1), mk(s.rear, 1, 2), mk(s.rear, -1, 3)];
    // Strut mount height so that the car sits at ride height with the CG at cgHeight.
    const wf = (s.mass * G * -s.rear.z) / (s.front.z - s.rear.z) / 2, wr = (s.mass * G * s.front.z) / (s.front.z - s.rear.z) / 2;
    s.front.static = wf / s.front.k; s.rear.static = wr / s.rear.k;
    s.front.fz0 = wf; s.rear.fz0 = wr;
    this.L0 = 0.42;                                       // strut length at full droop
    for (const w of this.wheels) w.y = this.L0 - w.ax.static + s.wheelR - s.cgHeight;
    this.rpm = s.engine.idle; this.we = s.engine.idle / RPM;
    this.gear = 2; this.shiftT = 0; this.shiftTo = 2; this.boost = 0; this.limiter = 0; this.load = 0; this.throttle = 0;
    this.gearHold = 0;
  }

  setMode(name) { this.mode = MODES[name] || MODES.rally; this.assist = this.mode.assist; this.carve = 0; this.wound = 0; this.setLevel(this.levelId || 'medium'); this.eng ||= ENGINES.stock; }

  /** How strongly power slides are at work: the driving mode and the sliding setting together. */
  get power() { return (this.mode.power || 0) * sat(0.35 + 0.75 * this.slide); }

  /** easy, medium or hard. Real has no such thing. */
  setLevel(k) { this.levelId = k; this.level = this.mode.power ? LEVELS[k] || LEVELS.medium : NO_LEVEL; }

  /** stock, tuned or monster. */
  setEngine(k) { this.engineId = k; this.eng = ENGINES[k] || ENGINES.stock; }

  /**
   * The guide. Looks where the car will be in a moment: if that is off the road it steers and leans back towards it,
   * and it lifts and brakes when the bend ahead is tighter than the tyres can manage. Does nothing while all is well.
   */
  _guide(speed) {
    const g = this.g || (this.g = { steer: 0, brake: 0, lift: 0, push: 0, n: 0 }), k = Math.max(this.mode.guide, this.mode.care), V = this.level; if (!k || !(V.slow || V.edge)) { g.steer = g.brake = g.lift = g.push = 0; return g; }
    if (g.n++ % 6) return g; const road = this.land.road, q = this._gq || (this._gq = {}), v = Math.max(speed, 1); let over = 0;
    for (const t of [0, 0.35, 0.7]) { road.sample(this.s + v * t, q); const lat = (this.pos.x + this.vel.x * t - q.x) * Math.cos(q.th) - (this.pos.z + this.vel.z * t - q.z) * Math.sin(q.th), m = Math.max(0.6, q.hw - 1.25), o = lat > m ? lat - m : lat < -m ? lat + m : 0; if (Math.abs(o) > Math.abs(over)) over = o; }
    const on = k * smoothstep(3, 9, this.vF) * (1 - smoothstep(9, 16, Math.abs(this.lat || 0)));
    g.steer = -clamp(over * 0.34, -0.8, 0.8) * on * V.edge; g.push = -clamp(over * 2.6, -5.5, 5.5) * on * V.edge; if (!V.slow) { g.lift = g.brake = 0; return g; }
    // The fastest it could go now and still make every bend in reach.
    const S = SURF[this.wheels[2].surf] || SURF.gravel, grip = G * S.mu * this.spec.grip * (1.02 + 1.05 * this.power); let vm = 99;
    for (let d = 6; d < v * 2.4 + 12; d += 6) { road.sample(this.s + d, q); vm = Math.min(vm, Math.sqrt(grip / Math.max(Math.abs(q.k), 0.002) + 2 * (5.5 + 2.5 * this.power) * d)); }
    const fast = (speed - vm) / Math.max(8, vm); g.lift = sat(fast * 9 + 0.35) * on; g.brake = sat((fast - 0.03) * 4.5) * 0.7 * on; return g;
  }

  place(s, lat = 0) {
    const r = this.land.road.sample(s, {});
    this.s = s;
    const x = r.x + Math.cos(r.th) * lat, z = r.z - Math.sin(r.th) * lat;
    this.pos.x = x; this.pos.z = z;
    this.pos.y = this.land.heightNear(x, z, s, this._info) + this.spec.cgHeight + 0.05;
    const n = this.land.normal(x, z, s, v3(), 1.0);
    // Heading first, then lean to match the ground.
    const h = r.th * 0.5;
    this.q = { x: 0, y: Math.sin(h), z: 0, w: Math.cos(h) };
    const tilt = { x: n.z, y: 0, z: -n.x, w: 1 + n.y }; // rotation taking +Y to n
    const l = Math.hypot(tilt.x, tilt.z, tilt.w);
    tilt.x /= l; tilt.z /= l; tilt.w /= l;
    this.q = qmul(tilt, this.q);
    for (const a of ['x', 'y', 'z']) { this.vel[a] = 0; this.w[a] = 0; }
    for (const w of this.wheels) { w.w = 0; w.c = w.cPrev = w.ax.static; w.airT = 0; w.contact = false; w.sink = 0; }
    this.we = this.spec.engine.idle / RPM; this.gear = 2; this.shiftT = 0; this.boost = 0; this.steerNow = 0; this.hold = 0; this.fell = 0; this.aim = this.aimV = this.lean = this.deep = this.rule = 0;
    this._axes(); this._save();
    this.airTime = 0; this.speed = 0; this.beta = 0; this.vF = 0; this.grounded = 4; this.lat = lat;
  }

  _save() { Object.assign(this.prev.pos, this.pos); Object.assign(this.prev.q, this.q); }

  _axes() {
    const { x, y, z, w } = this.q;
    const X = this.X, Y = this.Y, Z = this.Z;
    X.x = 1 - 2 * (y * y + z * z); X.y = 2 * (x * y + w * z); X.z = 2 * (x * z - w * y);
    Y.x = 2 * (x * y - w * z); Y.y = 1 - 2 * (x * x + z * z); Y.z = 2 * (y * z + w * x);
    Z.x = 2 * (x * z + w * y); Z.y = 2 * (y * z - w * x); Z.z = 1 - 2 * (x * x + y * y);
  }

  /** World velocity of a point given relative to the CG (world axes). */
  velAt(rx, ry, rz, out) {
    const w = this.w, v = this.vel;
    out.x = v.x + w.y * rz - w.z * ry;
    out.y = v.y + w.z * rx - w.x * rz;
    out.z = v.z + w.x * ry - w.y * rx;
    return out;
  }

  addForce(fx, fy, fz, rx, ry, rz) {
    this.F.x += fx; this.F.y += fy; this.F.z += fz;
    this.T.x += ry * fz - rz * fy; this.T.y += rz * fx - rx * fz; this.T.z += rx * fy - ry * fx;
  }

  /** Instant change of momentum at a point, used by collisions. */
  impulse(jx, jy, jz, rx, ry, rz) {
    const m = this.spec.mass;
    this.vel.x += jx / m; this.vel.y += jy / m; this.vel.z += jz / m;
    const t = { x: ry * jz - rz * jy, y: rz * jx - rx * jz, z: rx * jy - ry * jx };
    const I = this.spec.inertia, X = this.X, Y = this.Y, Z = this.Z;
    const a = dot(t, X) / I[0], b = dot(t, Y) / I[1], c = dot(t, Z) / I[2];
    this.w.x += X.x * a + Y.x * b + Z.x * c;
    this.w.y += X.y * a + Y.y * b + Z.y * c;
    this.w.z += X.z * a + Y.z * b + Z.z * c;
  }

  /** Effective inverse mass at a point along a direction. */
  invMass(nx, ny, nz, rx, ry, rz) {
    const t = { x: ry * nz - rz * ny, y: rz * nx - rx * nz, z: rx * ny - ry * nx };
    const I = this.spec.inertia;
    return 1 / this.spec.mass + dot(t, this.X) ** 2 / I[0] + dot(t, this.Y) ** 2 / I[1] + dot(t, this.Z) ** 2 / I[2];
  }

  torqueAt(rpm) {
    const T = this.spec.engine.torque;
    for (let i = 1; i < T.length; i++) if (rpm < T[i][0]) return lerp(T[i - 1][1], T[i][1], (rpm - T[i - 1][0]) / (T[i][0] - T[i - 1][0]));
    return 0;
  }

  shift(dir) {
    const g = clamp(this.gear + dir, 0, this.spec.gears.length - 1);
    if (g === this.gear || this.shiftT > 0) return;
    this.shiftTo = g; this.shiftT = this.spec.shiftTime * (dir < 0 ? 1.15 : 1);
    this.gearHold = 0.2; this.upHold = dir > 0 ? 1.1 : 0;
    this.events.push({ type: 'shift', dir, rpm: this.rpm });
  }

  step(dt = STEP) {
    this._save();
    const sp = this.spec, inp = this.input, wh = this.wheels;
    const X = this.X, Y = this.Y, Z = this.Z;
    this.F.x = 0; this.F.y = -G * sp.mass; this.F.z = 0; this.T.x = this.T.y = this.T.z = 0;

    const vF = dot(this.vel, Z), vL = dot(this.vel, X), wy = dot(this.w, Y);
    const speed = Math.hypot(this.vel.x, this.vel.z);
    this.speed = speed; this.vF = vF;
    this.beta = speed > 1.5 ? Math.atan2(vL, Math.abs(vF)) : 0; // + = sliding to the left

    // --- Steering ----------------------------------------------------------------------------
    // The wheels self-align towards the way the front axle is really travelling, exactly as castor
    // makes them do on a real car. The driver's input is slip angle asked for on top of that.
    const lock = sp.maxSteer;
    const follow = vF > 2 ? Math.atan2(vL + wy * sp.front.z, vF) : 0;
    const authority = lerp(lock, 0.185, smoothstep(3, 22, speed));
    const help = lerp(0.76, 0.94, this.assist)   /* castor alone does most of it */ * smoothstep(2, 7, vF);
    const guide = this._guide(speed), steerIn = clamp(inp.steer + guide.steer, -1, 1), wish = this._wish(steerIn, dt), calm = this.mode.calm, soft = this.mode.soft;
    let target = clamp(follow * help + lerp(steerIn, wish, 0.4 * calm) * authority, -lock, lock);
    this.steerNow = (this.steerNow || 0) + clamp(target - (this.steerNow || 0), -5.5 * dt, 5.5 * dt);
    const hurt = this.mode.hurt; target = this.steerNow + this.damage.toe * (1 + 1.5 * hurt);
    for (const w of wh) w.steer = (w.front ? target : 0) + this.bent[w.i] * hurt;

    // --- Suspension --------------------------------------------------------------------------
    const v = this._v || (this._v = v3());
    let grounded = 0; const live = this.land.live, wetG = live.wet;
    for (const w of wh) {
      const ax = X.x * w.x + Y.x * w.y + Z.x * w.z, ay = X.y * w.x + Y.y * w.y + Z.y * w.z, az = X.z * w.x + Y.z * w.y + Z.z * w.z;
      const reach = w.L + sp.wheelR;
      const cx = this.pos.x + ax - Y.x * reach, cz = this.pos.z + az - Y.z * reach;
      const info = this._info;
      let g = this.land.heightNear(cx, cz, this.s, info);
      w.edge = info.edge; w.lat = info.lat; w.s = info.s; w.depth = info.depth + live.flood; w.mud = Math.max(0, info.mud || 0);   // sand is stored as mud below zero
      const made = info.sw > 0.5 && info.edge < 0.3 ? ROADS[info.sf] : '', ploughed = made === 'tar' || made === 'cob';         // these are ploughed and gritted in winter
      const white = w.white = !ploughed && !(info.roof > 0.2) && Math.max(live.snow * (1 - smoothstep(0.18, 0.5, info.ds || 0)), smoothstep(0.30, 0.64, info.sn || 0)) > 0.5; w.red = made === 'clay'; w.damp = ploughed ? Math.max(wetG, 0.7 * Math.max(live.snow, info.sn || 0)) : wetG;
      w.surf = info.edge > 0.35 ? (white ? 'deep' : info.ds > 0.5 ? 'sand' : 'grass') : w.mud > 0.55 ? 'mud' : white ? 'snow' : info.mud < -0.45 ? 'sand' : made && made !== 'lane' ? made : 'gravel';
      const uy = Math.max(0.25, Y.y);
      // The ground gives. What the tyre meets just ahead decides how much soil there is left to squash.
      if (w.contact) {
        const vs = Math.max(speed, 0.01), ux = this.vel.x / vs, uz = this.vel.z / vs, lead = 0.24 * sat(speed / 2), r = this.ruts.at(cx + ux * lead, cz + uz * lead);
        w.rut = r; const old = Math.max(0, -r), z = Math.max(sinkage(w.surf, w.fz, w.k, w.sink, sp.wheelR, w.mud, wetG, w.surf === 'deep' || w.surf === 'grass' || w.surf === 'sand' ? 1 : looseness(info.lat, info.hw) * (w.surf === 'snow' ? 1 + 1.6 * live.fresh : 1)), old * (w.surf === 'mud' ? 1.03 : 1.01));
        w.sink += (Math.min(z, SOIL[w.surf].cap * (w.surf === 'snow' ? 1.3 + 2 * live.fresh : 1.3)) - w.sink) * (1 - Math.exp(-dt * (3 + speed / 0.5))); w.fresh = Math.max(0, w.sink - old);
        const mx = cx - w.mx, mz = cz - w.mz;
        if (mx * mx + mz * mz > 0.0064) {
          const l = Math.hypot(mx, mz), far = l > 1.5, c = Math.abs(mx * Z.x + mz * Z.z) / l, half = TYRE * 0.5 + 0.06 * (1 - c), heap = (SOIL[w.surf].out * half * 2 * w.fresh) / 0.17, lean = clamp((mx * X.x + mz * X.z) / l, -1, 1) * Math.sign(mx * Z.x + mz * Z.z || 1);
          if (!far) for (let q = 0; q < l; q += 0.11) this.ruts.press(w.mx + (mx * q) / l, w.mz + (mz * q) / l, mz / l, -mx / l, half, w.sink, heap * (1 + lean), heap * (1 - lean));
          w.mx = cx; w.mz = cz;
        }
        w.heave = Math.max(0, r) * 0.35;
      } else { w.sink = 0; w.rut = 0; w.fresh = 0; w.heave = 0; w.mx = cx; w.mz = cz; }
      const firm = g; w.wl = firm + w.depth; g += w.heave - w.sink - 0.055 * this.flat[w.i];
      // The contact patch is long enough to swallow single stones.
      w.gf = w.contact ? w.gf + (g - w.gf) * Math.min(1, 0.35 + (speed * dt) / 0.24) : g;
      const L = (this.pos.y + ay - w.gf) / uy - sp.wheelR;
      w.cPrev = w.c;
      if (L < this.L0 && Y.y > 0.1) {
        w.c = Math.min(this.L0 - L, 0.5); w.contact = true; grounded++;
      } else { w.c = 0; w.contact = false; }
      w.L = clamp(L, this.L0 - sp.travel - 0.05, this.L0);
      w.px = cx; w.py = w.gf; w.pz = cz;
      if (w.contact) {
        const e = 0.3;
        const hx = this.land.heightNear(cx + e, cz, this.s, this._i2 || (this._i2 = {})), hz = this.land.heightNear(cx, cz + e, this.s, this._i2);
        const nx = -(hx - firm), nz = -(hz - firm), l = Math.hypot(nx, e, nz);
        w.nx = nx / l; w.ny = e / l; w.nz = nz / l;
      }
    }
    for (const w of wh) {
      w.fz = 0;
      if (!w.contact) { w.airT += dt; continue; }
      const A = w.ax, other = wh[w.i ^ 1];
      let cd = (w.c - w.cPrev) / dt;
      if (w.airT > 0.05) cd = Math.max(0, -dot(this.vel, Y));      // first touch after flight
      // Digressive dampers: firm for body control, soft over stones.
      const knee = 0.22, cv = Math.abs(cd), sg = Math.sign(cd);
      const rate = cd > 0 ? A.bump : A.rebound;
      const fd = sg * rate * (cv < knee ? cv : knee + (cv - knee) * 0.34);
      let f = A.k * w.c + fd + A.arb * (w.c - other.c);
      const over = w.c - (sp.travel - 0.03);
      if (over > 0) {
        f += 190000 * over + 5200 * Math.max(0, cd);
        if (over > 0.022 && cd > 1.1 && w.airT === 0) this.events.push({ type: 'bottom', v: cd, w: w.i });
      }
      if (w.airT > 0.12) this.events.push({ type: 'land', v: cd, air: w.airT, w: w.i });
      w.airT = 0;
      w.fz = clamp(f, 0, 42000);
    }

    // Long-travel springs for jumps: the fall is caught over the whole stroke, and the car does not bounce back up. It holds
    // the car by its middle, not wheel by wheel, or a jump that lands sideways would trip over the first wheel to touch.
    if (soft) {
      if (!grounded) this.fell = this.airTime > 0.12 ? 0.4 : this.fell; else if (this.fell > 0) {
        this.fell -= dt; let nx = 0, ny = 0, nz = 0; for (const w of wh) if (w.contact) { nx += w.nx; ny += w.ny; nz += w.nz; } const l = Math.hypot(nx, ny, nz) || 1; nx /= l; ny /= l; nz /= l;
        const vn = this.vel.x * nx + this.vel.y * ny + this.vel.z * nz, f = -soft * sp.mass * (vn < 0 ? 13 : 3) * vn; this.F.x += nx * f; this.F.y += ny * f; this.F.z += nz * f;
      }
    }

    // --- Driveline ---------------------------------------------------------------------------
    const E = sp.engine;
    let thr = inp.throttle * (1 - 0.9 * guide.lift);
    const driven = sp.drive[0] > 0 ? [0, 1, 2, 3] : [2, 3];
    if (this.shiftT > 0) {
      this.shiftT -= dt;
      thr = this.shiftTo < this.gear ? 0.75 : 0;                     // blip going down, cut going up
      if (this.shiftT <= 0) { this.gear = this.shiftTo; this.shiftT = 0; }
    }
    const eng = this.eng, ratio = sp.gears[this.gear] * sp.final * eng.gear;
    let wd = 0;
    for (const i of driven) wd += wh[i].w * (sp.drive[wh[i].front ? 0 : 1] / 2);
    const rpm = this.we * RPM;
    if (rpm > E.limit) this.limiter = 0.035;
    if (this.limiter > 0) { this.limiter -= dt; thr = 0; }
    // A good right foot: feather the throttle once the tyres are well past their best,
    // and more so when the tail is a long way out.
    // A key is all or nothing, so even Real mode keeps some of this.
    const foot = Math.max(this.assist, this.mode.foot || 0);
    if (foot > 0 && this.gear > 1) {
      let k = 0;
      for (const i of driven) k = Math.max(k, wh[i].contact ? wh[i].k : 0);
      const H = sp.help, dr = this.driftMax(), cut = H.tc * (1.2 - 0.45 * this.slide) * (1 - this.power * lerp(0.55, 0.92, smoothstep(0.15, 0.4, Math.abs(this.beta)))) * smoothstep(0.22, 0.8, k) + 0.45 * smoothstep(dr, dr + 0.35, Math.abs(this.beta)) * smoothstep(5, 12, speed);
      this.tc = (this.tc || 0) + (cut - (this.tc || 0)) * damp(18, dt);
      thr *= 1 - Math.min(0.8, this.tc) * foot;
    }
    // Turbo lag for the WRC car.
    if (E.turbo) this.boost += (sat(thr * smoothstep(2200, 4200, rpm)) - this.boost) * damp(thr > 0.4 ? 5.5 : 2.5, dt);
    const trq = this.torqueAt(rpm) * eng.torque * (E.turbo ? lerp(0.5, 1, this.boost) : 1) * (1 - (0.2 + 0.5 * hurt) * this.damage.engine) * (1 + 0.45 * this.power * smoothstep(0.2, 0.45, Math.abs(this.beta)));
    const friction = 9 + rpm * 0.0082;
    let te = thr * (trq + friction) - friction;
    if (rpm < E.idle) te += (E.idle - rpm) * 0.35;
    this.throttle = thr; this.load = thr;
    const engaged = this.shiftT > 0 || this.gear === 1 ? 0 : 1;
    // The clutch slips at a standing start so the engine can stay on the cam.
    const roll = Math.abs(wd * ratio) * RPM;
    const bite = roll > 3000 ? 1 : lerp(smoothstep(E.idle * 0.95, 4800, rpm), 1, smoothstep(1800, 3000, roll));
    const cap = engaged * (E.turbo ? 900 : 520) * eng.torque * bite;
    const kc = 14;
    const tc = clamp(kc * (this.we - wd * ratio), -cap, cap);
    this.we = Math.max(30, this.we + ((te - tc) / E.inertia) * dt);
    this.rpm = this.we * RPM;
    const out = tc * ratio * 0.93;
    const slipping = Math.abs(tc) >= cap - 1e-6;
    const stiff = engaged && !slipping ? kc * ratio * ratio * 0.5 : 0;

    // --- Tyres -------------------------------------------------------------------------------
    let maxSlip = 0;
    const abs = this.assist > 0.9;     // Real mode locks its brakes
    for (const w of wh) {
      const share = sp.drive[w.front ? 0 : 1] * 0.5;
      const other = wh[w.i ^ 1];
      let drive = out * share, dStiff = stiff * share * 2 * share;
      if (share > 0) {
        const cap2 = sp.lsd.preload + sp.lsd.lock * Math.abs(out) * share * 2;
        const kl = 70;
        const tl = clamp(kl * (other.w - w.w), -cap2, cap2);
        drive += tl; dStiff += kl * (Math.abs(tl) < cap2 ? 1 : 0.1);
        if (sp.drive[0] > 0) { // centre coupling
          const ax = w.front ? [wh[2], wh[3]] : [wh[0], wh[1]];
          const tm = clamp(40 * ((ax[0].w + ax[1].w) * 0.5 - w.w), -260, 260);
          drive += tm; dStiff += 40;
        }
      }
      let brakeT = Math.max(inp.brake, guide.brake) * w.ax.brake * (w.front ? 1 : 1) + (w.front ? 0 : inp.hand * 3000);
      if (inp.hand > 0.3 && share > 0 && !w.front) { drive *= 0.15; dStiff *= 0.15; } // handbrake frees the clutch

      let D = 0, fx = 0;
      if (w.contact && w.fz > 0) {
        // Contact frame: along the wheel, and across it, in the plane of the ground.
        const cs = Math.cos(w.steer), sn = Math.sin(w.steer);
        let dx = Z.x * cs + X.x * sn, dy = Z.y * cs + X.y * sn, dz = Z.z * cs + X.z * sn;
        const dn = dx * w.nx + dy * w.ny + dz * w.nz;
        dx -= dn * w.nx; dy -= dn * w.ny; dz -= dn * w.nz;
        const l = Math.hypot(dx, dy, dz) || 1; dx /= l; dy /= l; dz /= l;
        // left = up x forward
        const lx = w.ny * dz - w.nz * dy, ly = w.nz * dx - w.nx * dz, lz = w.nx * dy - w.ny * dx;
        const rx = w.px - this.pos.x, ry = w.py - this.pos.y, rz = w.pz - this.pos.z;
        this.velAt(rx, ry, rz, v);
        const vx = v.x * dx + v.y * dy + v.z * dz, vy = v.x * lx + v.y * ly + v.z * lz;
        w.vx = vx; w.vy = vy;

        const S = (this.power > 0 && SURF[w.surf].play) || SURF[w.surf];
        let mu = S.mu * (S.wet ? 1 - S.wet * w.damp : 1) * sp.grip * this.mode.grip * (1 - 0.42 * this.flat[w.i]) * (1 + sp.help.grip * this.assist) * (w.front ? sp.frontGrip : sp.rearGrip * (1.03 - 0.11 * this.slide));
        if (w.depth > 0) mu *= lerp(1, 0.66, sat(w.depth * 14) * smoothstep(6, 20, speed)); // aquaplane
        mu *= 1 - 0.07 * (w.fz / w.ax.fz0 - 1) * (w.fz > w.ax.fz0 ? 1 : 0.4);
        mu = Math.max(mu, 0.35);

        const den = Math.max(Math.abs(vx), Math.abs(w.w * sp.wheelR) * 0.55, 2.2);
        const sx = (w.w * sp.wheelR - vx) / den, sy = -vy / Math.max(Math.abs(vx), 2.2);
        const a = sx / S.peak, b = sy / (S.peak * 1.06);
        const rho = Math.hypot(a, b) + 1e-6;
        const B = Math.tan(Math.PI / (2 * S.tail));
        // Loose ground piles up beside a sliding tyre, so grip falls away gently past the peak.
        const curve = Math.sin(S.tail * Math.atan(B * rho));
        const F = mu * w.fz * curve;
        fx = (F * a) / rho;
        const fy = (F * b) / rho;
        D = (((mu * w.fz * curve) / rho / S.peak) * sp.wheelR) / den;
        w.k = sx; w.a = sy;
        w.slipX = w.w * sp.wheelR - vx; w.slipY = vy;
        w.slip = Math.hypot(w.slipX, vy);
        maxSlip = Math.max(maxSlip, w.slip);
        if (abs && (inp.brake > 0 || guide.brake > 0) && inp.hand < 0.3 && sx < -0.17 && speed > 4) brakeT *= clamp(1 - (-sx - 0.17) * 6, 0.12, 1);

        // Rolling drag, plus water and long grass dragging at the wheel.
        let drag = (S.drag + 0.07 * this.flat[w.i]) * w.fz * clamp(vx, -1, 1);
        if (w.depth > 0) drag += clamp(w.depth, 0, 0.3) * 62 * vx * Math.abs(vx) * 0.45;
        // Squashing fresh ground takes work; wheels that follow in a rut get it for nothing.
        const go = clamp(vx / 1.5, -1, 1); drag += 0.32 * compaction(w.surf, w.sink, Math.max(0, -w.rut), w.mud, wetG) * go;
        // Sideways, or locked up, the tyre has to push a wedge of soil along. And the walls of a rut steer it.
        const wall = Math.min(bulldoze(w.surf, w.sink, 0.45), w.fz * 0.35), rs = clamp((this.ruts.at(w.px + lx * 0.17, w.pz + lz * 0.17) - this.ruts.at(w.px - lx * 0.17, w.pz - lz * 0.17)) / 0.34, -0.5, 0.5);
        const push = -wall * clamp(vy / 3, -1, 1) - w.fz * rs * 0.28 * smoothstep(1, 5, speed); if (w.slipX < -1) drag += wall * 0.7 * sat(-w.slipX / 6) * Math.sign(vx);
        // The contact force acts part-way up towards the CG, standing in for suspension anti-roll geometry.
        const lift = 0.22 * sp.cgHeight;
        this.addForce(
          w.nx * w.fz + dx * (fx - drag) + lx * (fy + push),
          w.ny * w.fz + dy * (fx - drag) + ly * (fy + push),
          w.nz * w.fz + dz * (fx - drag) + lz * (fy + push),
          rx + Y.x * lift, ry + Y.y * lift, rz + Y.z * lift);
      } else { w.slip = 0; w.k = 0; w.a = 0; w.slipX = 0; w.slipY = 0; }
      const I = sp.wheelInertia + dt * (sp.wheelR * D + dStiff);
      let nw = w.w + (dt * (drive - sp.wheelR * fx)) / I;
      const db = (brakeT * dt) / I;
      nw = nw > 0 ? Math.max(0, nw - db) : Math.min(0, nw + db);
      w.w = clamp(nw, -90, 260);
      w.rot += w.w * dt;
    }
    this.maxSlip = maxSlip;

    // --- Air ---------------------------------------------------------------------------------
    const va = Math.hypot(this.vel.x, this.vel.y, this.vel.z);
    const da = 0.6 * sp.cda * va;
    this.F.x -= da * this.vel.x; this.F.y -= da * this.vel.y; this.F.z -= da * this.vel.z;
    const down = 0.6 * sp.down * vF * vF;
    this.F.x -= Y.x * down; this.F.y -= Y.y * down; this.F.z -= Y.z * down;

    this.grounded = grounded;
    if (grounded === 0) this.airTime = (this.airTime || 0) + dt;
    else {
      if (this.airTime > 0.25) this.events.push({ type: 'jump', air: this.airTime });
      this.airTime = 0;
    }
    if (grounded === 0 && Y.y > 0.3) {
      // In flight the car is eased level with the way it is travelling, so jumps land wheels down.
      const vy = clamp(this.vel.y / Math.max(8, speed), -0.22, 0.12);
      const pitchErr = vy - Z.y;                       // want the nose along the flight path
      const rollErr = -X.y;
      this._bodyTorque(-pitchErr * 5200 - dot(this.w, X) * 1500, 0, rollErr * (2600 + 5000 * this.power) - dot(this.w, Z) * (700 + 1300 * this.power));
    }
    // Flying sideways is fine; coming round in the air, or tipping over off one wheel, is not, unless you are driving for real.
    if (grounded < 3 && this.power > 0 && speed > 6) { const a = Math.atan2(vL, vF), past = Math.max(0, Math.abs(a) - this.driftMax() * 0.8); this._bodyTorque(0, (Math.sign(a) * Math.min(past * 14000, 9000) - wy * 3800) * this.power * (1 - grounded / 4), (-X.y * 16000 - dot(this.w, Z) * 3600) * this.power * (1 - grounded / 4)); }
    // --- Driver aids ---------------------------------------------------------------------------
    if (grounded > 1) {
      // Slide control. Steering asks for a drift angle; within it the tyres alone decide. Past it, or once
      // the wheel is straight again, a steady hand brings the car back in line with where it is going.
      const H = sp.help, pw = this.power, on = this.assist * (1 - 0.85 * inp.hand * (1 - pw)) * smoothstep(4, 11, vF) * (grounded / 4);
      if (on > 0) {
        const push = wish, dr = this.driftMax(), lo = Math.min(0, -push * dr) - 0.05, hi = Math.max(0, -push * dr) + 0.05;
        const over = this.beta > hi ? this.beta - hi : this.beta < lo ? this.beta - lo : 0;
        const path = this.pathRate || 0;                        // how fast the direction of travel is turning
        const free = 1 - (this.rule || 0);                      // _arc has the tail in hand: the rest of this keeps out of it
        this._bodyTorque(0, clamp(over * H.k, -5200 - 4000 * pw, 5200 + 4000 * pw) * on * free, 0);
        // Straight on, or let go of: no wagging from side to side. But a tail that is out on the wrong side for the bend may come round.
        if (this.mode.steady) { const back = this.beta * (path - wy) < 0 ? 1 : 0.3 + 0.7 * (1 - Math.abs(push)); this._bodyTorque(0, -(wy - path) * 9000 * this.mode.steady * (1 - 0.8 * inp.hand) * back * (push * (path - wy) < 0 ? 1 - 0.85 * sat(push * this.beta * 6) : 1) * on * free, 0); }
        const spinning = (wy - path) * -Math.sign(this.beta || 1) > 0 ? smoothstep(0, 0.22, Math.abs(over)) : 0.35 * smoothstep(0.02, 0.2, Math.abs(over));
        this._bodyTorque(0, -(wy - path) * H.d * spinning * on * free, 0);
        // Hold the wheel over with the power on and the tail comes round willingly, then hangs there; the
        // engine keeps the car moving through the slide instead of scrubbing all its speed away.
        const gas = sat(inp.throttle * 1.4 - 0.2), want = -push * dr * 0.88, ask = this.slide * gas * Math.abs(push) * smoothstep(7, 14, vF) * on;
        if (ask > 0.01) this._bodyTorque(0, clamp((this.beta - want) * H.k * 0.42, -3600, 3600) * ask * (1 - pw), 0);
        const carry = this.slide * gas * smoothstep(0.12, 0.5, Math.abs(this.beta)) * (1 - smoothstep(26, 38, speed)) * 4.4 * sp.mass * on * (1 - pw);
        if (carry > 0 && speed > 5) { this.F.x += (this.vel.x / speed) * carry; this.F.z += (this.vel.z / speed) * carry; }
      }
      if (pw > 0) this._powerSlide(pw, wish, sat(inp.throttle * 1.4 - 0.2), this.driftMax(), speed, wy, this.pathRate || 0, Math.atan2(vL, vF), this.assist * grounded / 4, guide);
      // The berm: passing cars sweep loose gravel into a bank along the outside of a bend, and a sliding
      // car can lean on it. It only holds someone who is already steering the right way.
      if (this.assist > 0 && speed > 7 && this.roadTh !== undefined) {
        const ct = Math.cos(this.roadTh), st = Math.sin(this.roadTh), vl = this.vel.x * ct - this.vel.z * st, ahead = this.lat + vl * 0.5, side = Math.sign(ahead), edge = Math.abs(ahead) - (this.roadHw || 3.9);
        const lean = smoothstep(-1.7, 0.1, edge) * (1 - smoothstep(1.2, 3.2, Math.abs(this.lat) - (this.roadHw || 3.9))) * lerp(0.25, 1, sat(-inp.steer * side * 1.6)) * (vl * side > -0.5 ? 1 : 0);
        if (lean > 0) { const f = -side * lean * this.assist * sp.help.berm * (1 + 1.6 * this.power) * (wh[0].white ? 1.7 : 1) * sp.mass * (grounded / 4); this.F.x += ct * f; this.F.z -= st * f; }
        if (guide.push) { const f = guide.push * sp.mass * (grounded / 4); this.F.x += ct * f; this.F.z -= st * f; }
      }
      this._bodyTorque(0, -wy * 420, 0);
      if (speed > 2) this._helpingHand(steerIn, speed, grounded / 4, this.mode.care ? guide.brake : 0);
      const tip = 0.86 + 0.1 * this.power; if (Y.y < tip) this._bodyTorque(0, 0, (-X.y * 9000 - dot(this.w, Z) * 1800) * (1 + 1.6 * this.power)); // lean back before it rolls over
    }
    this._bodyContacts(dt);

    // --- Integrate ---------------------------------------------------------------------------
    const m = sp.mass;
    this.vel.x += (this.F.x / m) * dt; this.vel.y += (this.F.y / m) * dt; this.vel.z += (this.F.z / m) * dt;
    const I = sp.inertia, w = this.w;
    const wx = dot(w, X), wY = dot(w, Y), wz = dot(w, Z);
    const tx = dot(this.T, X) - (I[2] - I[1]) * wY * wz, ty = dot(this.T, Y) - (I[0] - I[2]) * wz * wx, tz = dot(this.T, Z) - (I[1] - I[0]) * wx * wY;
    const ax = (tx / I[0]) * dt, ay = (ty / I[1]) * dt, az = (tz / I[2]) * dt;
    w.x += X.x * ax + Y.x * ay + Z.x * az;
    w.y += X.y * ax + Y.y * ay + Z.y * az;
    w.z += X.z * ax + Y.z * ay + Z.z * az;
    const wl = Math.hypot(w.x, w.y, w.z);
    if (wl > 9) { w.x *= 9 / wl; w.y *= 9 / wl; w.z *= 9 / wl; }
    if (speed < 0.4 && inp.throttle < 0.02 && grounded > 2) { const d = 1 - 6 * dt; this.vel.x *= d; this.vel.z *= d; w.y *= d; }
    this.pos.x += this.vel.x * dt; this.pos.y += this.vel.y * dt; this.pos.z += this.vel.z * dt;
    const q = this.q, h = dt * 0.5;
    const nq = {
      x: q.x + h * (w.x * q.w + w.y * q.z - w.z * q.y),
      y: q.y + h * (w.y * q.w + w.z * q.x - w.x * q.z),
      z: q.z + h * (w.z * q.w + w.x * q.y - w.y * q.x),
      w: q.w - h * (w.x * q.x + w.y * q.y + w.z * q.z),
    };
    const l = Math.hypot(nq.x, nq.y, nq.z, nq.w);
    q.x = nq.x / l; q.y = nq.y / l; q.z = nq.z / l; q.w = nq.w / l;
    this._axes();
    if (speed > 3) this.pathRate = lerp(this.pathRate || 0, (this.F.x * this.vel.z - this.F.z * this.vel.x) / (m * speed * speed), damp(14, dt)); else this.pathRate = 0;

    this.land.road.projectNear(this.pos.x, this.pos.z, this.s, this._pj || (this._pj = {}));
    if (this._pj.dist > this._pj.hw + 3 && (this._rlT = (this._rlT || 0) + 1) % 20 === 0) {
      const p = this.land.road.relocate(this.pos.x, this.pos.z, this._pj.s, this._pj.dist);
      if (p) this.land.road.projectNear(this.pos.x, this.pos.z, p.s, this._pj);
    }
    this.s = this._pj.s; this.lat = this._pj.lat; this.roadTh = this._pj.th; this.roadHw = this._pj.hw;
    this._autobox(dt, wd * ratio * RPM, vF);
  }

  /** The widest angle the slide control lets the car hang at, in radians. */
  driftMax() { return Math.min(0.98, this.spec.help.drift * (0.62 + 0.76 * this.slide) * (1 + this.spec.help.wide * this.power)); }

  /**
   * What the driver means by the keys, as opposed to what they say. A key is all or nothing: held, the tail goes out; let go, it
   * snaps back, and a corner taken in taps becomes a wag. So a slide builds up smoothly, and while the bend goes on and the power
   * is on, letting go only lets it fade. Steering the other way, or lifting, ends it at once.
   */
  _wish(steer, dt) {
    const calm = this.mode.calm; if (!calm) return steer;
    const h = this.hold || 0, inp = this.input, on = h * (this.roadK || 0) > 0 ? smoothstep(0.002, 0.007, Math.abs(this.roadK)) * sat(inp.throttle * 1.5) * smoothstep(0.08, 0.2, Math.abs(this.beta)) : 0;
    const rate = steer * h < 0 ? 11 : Math.abs(steer) >= Math.abs(h) ? ARC.up + 5 * inp.hand : lerp(6, ARC.fade, on);
    this.hold = h + (steer - h) * damp(rate, dt); return lerp(steer, this.hold, calm);
  }

  /** Better brakes and a keener nose than loose ground allows, for the modes that are there for fun. */
  _helpingHand(steer, speed, on, slow) {
    const M = this.mode, inp = this.input, brake = Math.max(inp.brake, slow), m = this.spec.mass, b = Math.abs(this.beta), fwd = smoothstep(1, 5, this.vF);
    if (M.stop && (brake > 0 || inp.hand > 0)) { const f = Math.min(6, brake * 5 + inp.hand * 3.4) * M.stop * this.eng.stop * on * fwd * m / speed; this.F.x -= this.vel.x * f; this.F.z -= this.vel.z * f; }
    const P = this.eng; if (P.shove && M.power && this.gear > 1) { const f = P.shove * this.throttle * (1 - inp.hand) * (1 - brake) * on * smoothstep(1, 6, speed) * (1 - smoothstep(0.85, 1.25, speed / (this.spec.help.top * P.top))) * m / Math.max(speed, 1); this.F.x += this.vel.x * f; this.F.z += this.vel.z * f; }
    if (M.bite && steer) { const c = steer * 3.6 * M.bite * on * fwd * smoothstep(6, 16, speed) * (1 - 0.6 * smoothstep(0.12, 0.35, b)) * m / speed; this.F.x += this.vel.z * c; this.F.z -= this.vel.x * c; }
  }

  /**
   * Power slides. Steering with the power on, or a pull on the handbrake, throws the tail out and holds it at an angle that
   * goes with the steering; letting go brings it back. Meanwhile the car keeps its pace, and is carried round the bend it is in.
   * None of this is how a tyre works. It is how a great driver makes it look.
   */
  _powerSlide(pw, push, gas, dr, speed, wy, path, ang, on, guide) {
    if (speed < 3) { this.carve = 0; return; } on *= smoothstep(3, 8, speed); const H = this.spec.help, m = this.spec.mass, inp = this.input, b = Math.abs(ang), side = Math.sign(ang), hand = sat(inp.hand * 1.5), in_ = smoothstep(0.12, 0.38, b);
    this._arc(pw, push, gas, hand, dr, speed, wy, path, ang, on);
    // It never goes round: past the angle asked for it is pushed back, the harder the further, and the swing is taken out of it.
    const past = b - dr * 1.15 - 0.06; if (past > 0) { const away = -(wy - path) * side; this._bodyTorque(0, side * (Math.min(past * H.k * 1.6, 11000) + Math.max(0, away) * H.d * 1.3) * Math.max(pw, this.mode.steady) * on, 0); }
    // Pace: whatever the tyres are scrubbing off is given back, and a little more, up to a good speed for the car.
    // Too fast for the bend, though, or on the way off the outside of it, and the slide is what slows the car down.
    let run = 0; if (this.roadTh !== undefined && Math.abs(this.roadK || 0) > 0.003) { const hw = this.roadHw || 3.9, vl = this.vel.x * Math.cos(this.roadTh) - this.vel.z * Math.sin(this.roadTh); run = smoothstep(hw - 2.8, hw - 1, -Math.sign(this.roadK) * (this.lat + vl * 0.5)); }
    const fast = speed * Math.sqrt(Math.abs(this.roadK || 0) / lerp(10.5, 14, this.mode.guide)), keep = sat(pw * 2.4) * on * gas * smoothstep(0.08, 0.28, b) * (1 - sat(inp.brake * 3)) * (1 - 0.7 * guide.lift) * (1 - smoothstep(1, 1.2, fast)) * (1 - 0.9 * run), along = (this.F.x * this.vel.x + this.F.z * this.vel.z) / speed / m, pull = lerp(2.4, 4.8, this.mode.guide) * (1 - smoothstep(0.68, 1, speed / (H.top * this.eng.top)));
    if (keep > 0 && along < pull) { const f = Math.min(pull - along, 16) * keep * m / speed; this.F.x += this.vel.x * f; this.F.z += this.vel.z * f; }
    // Out of it: a good long slide ends with a shove down the road.
    if (b > 0.3) this.wound = Math.min(1, this.wound + STEP / 1.8); else if (b < 0.2 && this.wound > 0) { const f = lerp(4, 6.5, this.mode.guide) * this.wound * pw * on * gas * (1 - smoothstep(0.8, 1.1, speed / (H.top * this.eng.top))) * m / speed; this.F.x += this.vel.x * f; this.F.z += this.vel.z * f; this.wound = Math.max(0, this.wound - STEP / 0.8); }
    // Line: the slide follows the road. In Arcade that is all but automatic: the steering says how far to hang the tail out and which side
    // of the road to use, and the edges are kept clear of. Elsewhere it only helps someone who is steering into the bend.
    if ((this._kn = (this._kn || 0) + 1) % 6 === 1) { const q = this._kq || (this._kq = {}); this.land.road.sample(this.s + speed * 0.24, q); this.roadK = q.k; }
    const k = this.roadK, turn = sat(push * Math.sign(k) * 1.6), auto = this.mode.guide * this.level.follow; this.flow = Math.max(in_, (this.flow || 0) - STEP / 0.9);      // keeps its hold while the tail swings across from one side to the other
    let a = speed * speed * k, will = this.flow * lerp(0.2, 1, turn);
    if (auto && this.roadTh !== undefined) {
      const ct = Math.cos(this.roadTh), st = Math.sin(this.roadTh), vl = this.vel.x * ct - this.vel.z * st, room = Math.max(0.5, (this.roadHw || 3.9) - 1.5), lat = this.lat || 0;
      let to = push * 3.4; to = clamp(to, (-room - lat) * 1.8, (room - lat) * 1.8);                    // sideways across the road, m/s
      a += clamp((to - vl) * 3.2, -15, 15) * auto; will = lerp(will, Math.max(this.flow, smoothstep(0.05, 0.2, Math.abs(k) * speed / 5) * lerp(0.3, 0.9, Math.max(turn, sat(Math.abs(push))))), auto);
      if (guide.brake > 0) { const f = guide.brake * 14 * pw * on * m / speed; this.F.x -= this.vel.x * f; this.F.z -= this.vel.z * f; }
    }
    const most = 15 + 13 * auto; a = clamp(a, -most, most); will *= Math.min(1, pw * lerp(1.6, 1, auto)) * on;
    this.carve = clamp(this.carve + ((a - speed * path) * 11 - this.carve * (1 - will) * 7) * STEP, -most, most); const c = (this.carve * will * m) / speed; this.F.x += this.vel.z * c; this.F.z -= this.vel.x * c;
  }

  /**
   * One clean arc. The angle asked for is not chased with a spring, it is drawn: `aim` sweeps out to it, stays there for as long as
   * the steering and the bend do, and sweeps home, and the car is held to that line. What the tyres pull it off by is measured and
   * leaned against, so the tail does not sag in the middle of a bend. A long slide opens up a little more as it goes.
   */
  _arc(pw, push, gas, hand, dr, speed, wy, path, ang, on) {
    const b = Math.abs(ang), out = smoothstep(0.1, 0.24, b), I = this.spec.inertia[1], drive = Math.max(gas, hand);
    const r = sat(pw * 3) * on * smoothstep(5, 9, speed) * Math.max(smoothstep(0.1, 0.4, Math.abs(push)) * Math.max(drive, 0.7 * out), out * 0.85); this.rule = r;
    if (r < 0.02) { this.aim = ang; this.aimV = clamp(path - wy, -1.5, 1.5); this.lean = 0; this.deep = 0; return; }
    this.deep = b > 0.3 && push * ang < 0 ? Math.min(1, this.deep + STEP / 2.2) : Math.max(0, this.deep - STEP / 0.5);
    const tight = smoothstep(0.012, 0.035, Math.abs(this.roadK || 0)), ask = -push * dr * (ARC.big + 0.16 * this.deep + 0.1 * tight + 0.08 * hand) * lerp(0.7, 1, drive), to = clamp(ask, -ARC.most, ARC.most), wide = Math.abs(to) > Math.abs(this.aim) && to * this.aim >= 0;
    const w = to * this.aim < 0 && Math.abs(this.aim) > 0.1 ? ARC.swap : wide ? ARC.go + 2 * hand : ARC.home, A = w * w * (to - this.aim) - 2 * w * this.aimV; this.aimV += A * STEP; this.aim += this.aimV * STEP;
    const off = ang - this.aim; this.lean = clamp((this.lean || 0) + off * ARC.ki * STEP * r, -10, 10);
    this._bodyTorque(0, clamp(I * (off * ARC.kp - (wy - path + this.aimV) * ARC.kd + this.lean - A * 0.7), -26000, 26000) * r, 0);
  }

  _bodyTorque(a, b, c) {
    const X = this.X, Y = this.Y, Z = this.Z;
    this.T.x += X.x * a + Y.x * b + Z.x * c; this.T.y += X.y * a + Y.y * b + Z.y * c; this.T.z += X.z * a + Y.z * b + Z.z * c;
  }

  _autobox(dt, wheelRpm, vF) {
    this.gearHold = Math.max(0, this.gearHold - dt); this.upHold = Math.max(0, (this.upHold || 0) - dt);
    // In a power slide it settles on one gear and lets the engine sing, rather than shifting with every wag of the tail.
    const sing = this.power * smoothstep(0.2, 0.4, Math.abs(this.beta)); if (sing < 0.1) this.gearHold = Math.min(this.gearHold, 0.2);
    if (!this.auto || this.shiftT > 0 || this.gearHold > 0) return;
    const sp = this.spec, top = sp.gears.length - 1;
    if (this.gear < 2) return;
    // Use road speed as well as wheel speed, so wheelspin alone does not hunt through the gears.
    const roadRpm = (lerp(Math.abs(vF), this.speed, 0.45 * sing) / sp.wheelR) * sp.gears[this.gear] * sp.final * this.eng.gear * RPM;
    const mix = lerp(roadRpm, wheelRpm, 0.45);
    if (this.rpm > sp.shiftUp && mix > sp.shiftUp * (0.72 + 0.33 * sing) && this.gear < top && this.input.throttle > 0.1 && this.grounded > 1) { this.shift(1); this.gearHold += 1.3 * sing; }
    else if (this.gear > 2) {
      const lower = roadRpm * (sp.gears[this.gear - 1] / sp.gears[this.gear]);
      const want = this.input.brake > 0.1 ? sp.shiftDown * 1.05 : this.input.throttle > 0.3 ? sp.shiftDown : sp.shiftDown * 0.7;
      if (lower < want * (1 + 0.22 * sing) && (this.upHold <= 0 || this.input.brake > 0.1)) { this.shift(-1); this.gearHold += 1.3 * sing; }
    }
  }

  // Bodywork touching the ground: belly, corners, roof.
  _bodyContacts(dt) {
    const b = this.spec.box, X = this.X, Y = this.Y, Z = this.Z;
    if (!this._pts) {
      const P = [];
      for (const sx of [1, -1]) {
        P.push([sx * b.hx * 0.86, b.y0 + 0.06, b.zf], [sx * b.hx * 0.9, b.y0 + 0.06, b.zr], [sx * b.hx, b.y0 + 0.02, 0],
          [sx * b.hx * 0.9, b.y1, b.zf - 0.15], [sx * b.hx * 0.95, b.y1, b.zr + 0.1], [sx * b.roofX, b.y2, b.roofF], [sx * b.roofX, b.y2, b.roofR]);
      }
      P.push([0, b.y0 + 0.02, b.zf], [0, b.y0 + 0.02, b.zr]);
      this._pts = P;
    }
    const v = this._v2 || (this._v2 = v3());
    this.scrape = 0;
    for (const p of this._pts) {
      const rx = X.x * p[0] + Y.x * p[1] + Z.x * p[2], ry = X.y * p[0] + Y.y * p[1] + Z.y * p[2], rz = X.z * p[0] + Y.z * p[1] + Z.z * p[2];
      const wx = this.pos.x + rx, wy = this.pos.y + ry, wz = this.pos.z + rz;
      if (wy > this.pos.y + 0.2 && Y.y > 0.6) continue;
      const g = this.land.heightNear(wx, wz, this.s, this._i2 || (this._i2 = {}));
      const pen = g - wy;
      if (pen <= 0) continue;
      const n = this.land.normal(wx, wz, this.s, this._n, 0.4);
      this.velAt(rx, ry, rz, v);
      const vn = v.x * n.x + v.y * n.y + v.z * n.z;
      const fn = clamp(pen * 95000 - vn * 5200, 0, 60000);
      const tx = v.x - vn * n.x, ty = v.y - vn * n.y, tz = v.z - vn * n.z, tl = Math.hypot(tx, ty, tz);
      const ff = Math.min(fn * 0.42, tl * 2600) / (tl + 1e-3);
      this.addForce(n.x * fn - tx * ff, n.y * fn - ty * ff, n.z * fn - tz * ff, rx, ry, rz);
      this.scrape = Math.max(this.scrape, sat(tl / 14) * sat(fn / 6000));
      if (vn < -2.2) this.events.push({ type: 'ground', v: -vn, p, n: { x: n.x, y: n.y, z: n.z } });
    }
  }
}

export function qmul(a, b) {
  return {
    w: a.w * b.w - a.x * b.x - a.y * b.y - a.z * b.z,
    x: a.w * b.x + a.x * b.w + a.y * b.z - a.z * b.y,
    y: a.w * b.y - a.x * b.z + a.y * b.w + a.z * b.x,
    z: a.w * b.z + a.x * b.y - a.y * b.x + a.z * b.w,
  };
}
