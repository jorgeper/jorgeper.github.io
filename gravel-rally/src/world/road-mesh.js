// The detailed strip of road, built 32 m at a time.
import * as THREE from 'three';
import { ROAD_CHUNK } from './gen.js';

export class RoadMesh {
  constructor(root, jobs, material) { this.root = root; this.jobs = jobs; this.mat = material; this.chunks = new Map(); this.ready = 0; }
  clear() {
    for (const c of this.chunks.values()) { c.dead = true; if (c.mesh) { this.root.remove(c.mesh); c.mesh.geometry.dispose(); } }
    this.chunks.clear(); this.ready = 0;
  }
  update(s, ahead = 620, behind = 160) {
    const a = Math.max(0, Math.floor((s - behind) / ROAD_CHUNK)), b = Math.floor((s + ahead) / ROAD_CHUNK);
    for (let i = a; i <= b; i++) if (!this.chunks.has(i)) {
      const c = { mesh: null }; this.chunks.set(i, c);
      this.jobs.run('ribbon', [i * ROAD_CHUNK], Math.max(0, i * ROAD_CHUNK - s) / 60 - 1).then((r) => {
        if (c.dead) return;
        const g = new THREE.BufferGeometry();
        g.setAttribute('position', new THREE.BufferAttribute(r.pos, 3));
        g.setAttribute('normal', new THREE.BufferAttribute(r.nor, 4, true));
        g.setAttribute('aRoad', new THREE.BufferAttribute(r.att, 4));
        g.setAttribute('aSurf', new THREE.BufferAttribute(r.surf, 4));
        g.setAttribute('aS', new THREE.BufferAttribute(r.uv, 2));
        if (!this.index) {
          const idx = [];
          for (let j = 0; j < r.rows; j++) for (let k = 0; k < r.nc - 1; k++) { const p = j * r.nc + k; idx.push(p, p + r.nc, p + 1, p + 1, p + r.nc, p + r.nc + 1); }
          this.index = new THREE.BufferAttribute(new Uint16Array(idx), 1);
        }
        g.setIndex(this.index); g.computeBoundingSphere();
        const m = new THREE.Mesh(g, this.mat);
        m.position.set(r.ox, r.oy, r.oz); m.receiveShadow = true; m.layers.enable(3); m.matrixAutoUpdate = false; m.updateMatrix(); m.matrixWorldNeedsUpdate = true;
        this.root.add(m); c.mesh = m; this.ready++;
      });
    }
    for (const [i, c] of this.chunks) if (i < a - 1 || i > b + 2) {
      if (c.mesh) { this.root.remove(c.mesh); c.mesh.geometry.dispose(); }
      c.dead = true; this.chunks.delete(i);
    }
  }
}
