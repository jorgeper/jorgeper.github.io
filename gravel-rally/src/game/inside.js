// Driving from the driver's seat: fetches the cockpit when it is first wanted, and switches the glass, the dirt and the dials over as you get in and out.
import { Cockpit } from '../car/cockpit.js';
import { Screen } from '../fx/screen.js';
import { CabinGlass } from '../render/cabin-glass.js';
import { VIEWS } from '../render/camera-rig.js';
import { damp, lerp, sat } from '../core/util.js';

export class Inside {
  constructor({ renderer, pipe, fx, rig, model, scene, camera }) { Object.assign(this, { renderer, pipe, fx, rig, model, scene, camera }); this.cockpit = new Cockpit(renderer); this.screen = new Screen(renderer, fx.sim.cam); this.glass = new CabinGlass(renderer, pipe); this.lens = fx.lens; this.on = false; rig.cockpit = this.cockpit; this.cockpit.model = model; this.cold = 0; }
  get wanted() { return !!VIEWS[this.rig.view].cockpit; }
  /** Make sure it is there. Resolves when you can look around in it. */
  async load() {
    const c = this.cockpit; if (c.ready && c.group.parent === this.model.body && this.fitted === this.model.body) return; if (this.busy) return this.busy;
    this.busy = (async () => { try { await c.load(this.model); this.screen.fit(this.model); this.glass.fit(this.model); this.fitted = this.model.body; c.u.uFine.value = this.pipe.q.sim === 'low' ? 0 : 1; if (c.group) { c.group.visible = true; await this.renderer.compileAsync(c.group, this.camera, this.scene).catch(() => {}); await this.renderer.compileAsync(this.glass.scene, this.camera).catch(() => {}); c.group.visible = this.on; } } catch (e) { console.warn('cockpit', e); this.failed = true; } this.busy = null; })(); return this.busy;
  }
  /** After the camera has been placed. o: what the dials should show. */
  frame(dt, car, wx, o) {
    const c = this.cockpit, on = this.rig.inside; if (on !== this.on) { this.on = on; c.show(on); this.screen.auto = this.lens.auto; if (on) this.screen.clear(); else this.lens.clear(); this.fx.lens = on ? this.screen : this.lens; this.pipe.first = true; } if (!on) return null;
    this.screen.auto = this.lens.auto; this.model.group.updateWorldMatrix(true, false); this.model.group.updateMatrixWorld(true); c.update(car, dt, o); const g = this.glass.u, m = wx.now, cold = sat(m.rain * 0.45 + wx.snowHere * 0.75 + m.night * 0.15); this.cold = lerp(this.cold, cold, damp(0.4, dt)); g.uFogK.value = this.cold * 0.75; g.uSnowK.value = sat(this.model.S.uCkB.value.w * 1.5) * sat(wx.snowHere * 3); return this.pass || (this.pass = { glass: this.glass, clear: 1.02, sim: null });
  }
  get through() { if (!this.pass) return null; this.pass.sim = this.screen.gone ? null : this.fx.overlay; return this.on ? this.pass : null; }
}
