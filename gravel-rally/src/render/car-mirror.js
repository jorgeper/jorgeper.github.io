// What the car's lacquer and glass really reflect: the road, the trees and the sky around it, redrawn one side per frame.
import * as THREE from 'three';
export class CarMirror {
  constructor(renderer, scene, size = 256) {
    this.r = renderer; this.scene = scene; this.rt = new THREE.WebGLCubeRenderTarget(size, { type: THREE.HalfFloatType, generateMipmaps: true, minFilter: THREE.LinearMipmapLinearFilter, magFilter: THREE.LinearFilter });
    this.cam = new THREE.CubeCamera(0.6, 900, this.rt); this.cam.coordinateSystem = renderer.coordinateSystem; this.cam.updateCoordinateSystem(); for (const c of this.cam.children) { c.layers.set(0); c.userData.all = true; } this.i = 0; this.full = true;
  }
  /** group: the car, which must not see itself. */
  update(pos, group, S) {
    const r = this.r, sm = r.shadowMap; sm.autoUpdate = false; const was = group.visible; group.visible = false; S.tCube.value = null; S.uCube.value = 0;     // torn-off panels wear the same paint: they must not look into the picture being drawn
    this.cam.position.set(pos.x, pos.y + 0.35, pos.z); this.cam.updateMatrixWorld(true);
    for (let n = this.full ? 6 : 1; n > 0; n--) { const f = this.i = (this.i + 1) % 6; this.rt.texture.generateMipmaps = n === 1; r.setRenderTarget(this.rt, f); r.clear(); r.render(this.scene, this.cam.children[f]); }
    this.full = false; sm.autoUpdate = true; group.visible = was; r.setRenderTarget(null); S.tCube.value = this.rt.texture; S.uCube.value = 1;
  }
}
