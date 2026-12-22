// Computer driver. Used for the attract mode behind the title screen and for automated testing.
import { clamp, wrapPi, sat } from '../core/util.js';

export class AutoDriver {
  constructor(car, pace = 0.9) { this.car = car; this.pace = pace; this.stuck = 0; }
  drive(dt) {
    const c = this.car, road = c.land.road, v = Math.max(c.speed, 1);
    const look = 6 + v * 0.55;
    const p = road.sample(c.s + look, {});
    // Cut towards the inside of the corner ahead.
    const inside = clamp(p.k * 60, -1.5, 1.5);
    const tx = p.x + Math.cos(p.th) * inside, tz = p.z - Math.sin(p.th) * inside;
    const want = Math.atan2(tx - c.pos.x, tz - c.pos.z);
    const dir = c.speed > 3 ? Math.atan2(c.vel.x, c.vel.z) : Math.atan2(c.Z.x, c.Z.z);
    const err = wrapPi(want - dir);
    c.input.steer = clamp(err * 3.4 - c.w.y * 0.05, -1, 1);
    let vmax = 60;
    for (let d = 4; d < 130; d += 4) {
      const q = road.sample(c.s + d, {});
      const vc = Math.sqrt(((c.wheels[2].white || c.land.snowS(c.s + d) > 0.5 ? 0.7 : 0.86) * 9.81 * this.pace) / (Math.abs(q.k) + 1e-4));
      vmax = Math.min(vmax, Math.sqrt(vc * vc + 2 * 5.2 * this.pace * d));
    }
    this.vmax = vmax;
    const dv = vmax - c.speed;
    c.input.throttle = dv > 0 ? sat(0.25 + dv * 0.3) : 0;
    c.input.brake = dv < -1 ? sat(-dv * 0.22) : 0;
    c.input.throttle *= 1 - 0.7 * sat((Math.abs(c.beta) - 0.35) * 2.5);
    c.input.hand = 0;
  }
}
