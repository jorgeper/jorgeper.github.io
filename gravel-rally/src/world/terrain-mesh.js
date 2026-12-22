// Quadtree of terrain chunks around the camera: 2 m detail nearby, hundreds of metres per chunk far away.
import * as THREE from 'three';

const N = 32, ROOT = 2048, LEAF = 64, RANGE = 5200;

function indexBuffer() {
  const m = N + 1, idx = [];
  for (let j = 0; j < N; j++) for (let i = 0; i < N; i++) {
    const a = j * m + i, b = a + 1, c = a + m, d = c + 1;
    if ((i + j) & 1) idx.push(a, c, b, b, c, d); else idx.push(a, c, d, a, d, b);
  }
  const s = m * m, e = (k, i) => (k === 0 ? i : k === 1 ? N * m + i : k === 2 ? i * m : i * m + N);
  for (let k = 0; k < 4; k++) for (let i = 0; i < N; i++) {
    const a = e(k, i), b = e(k, i + 1), c = s + k * m + i, d = c + 1;
    if (k === 0 || k === 3) idx.push(a, b, c, b, d, c); else idx.push(a, c, b, b, c, d);
  }
  return new THREE.BufferAttribute(new Uint16Array(idx), 1);
}

export class TerrainMesh {
  constructor(root, jobs, material) {
    this.root = root; this.jobs = jobs; this.mat = material; this.index = indexBuffer();
    this.nodes = new Map(); this.shown = new Set(); this.live = 0;
  }
  _node(x, z, size) {
    const key = size + ':' + x + ':' + z;
    let n = this.nodes.get(key);
    if (!n) { n = { key, x, z, size, mesh: null, state: 0, used: 0 }; this.nodes.set(key, n); }
    n.used = this.tick;
    return n;
  }
  _want(n, d) {
    if (n.state === 0) {
      n.state = 1;
      this.jobs.run('terrain', [n.x, n.z, n.size, N], d / 40).then((r) => {
        if (n.dead) return;
        const g = new THREE.BufferGeometry();
        g.setAttribute('position', new THREE.BufferAttribute(r.pos, 3));
        g.setAttribute('normal', new THREE.BufferAttribute(r.nor, 4, true));
        g.setAttribute('aGround', new THREE.BufferAttribute(r.att, 2));
        g.setIndex(this.index);
        g.boundingSphere = new THREE.Sphere(new THREE.Vector3(n.size / 2, (r.lo + r.hi) / 2, n.size / 2), Math.hypot(n.size * 0.7072, (r.hi - r.lo) / 2));
        const m = new THREE.Mesh(g, this.mat);
        m.position.set(n.x, 0, n.z); m.receiveShadow = true; m.castShadow = n.size <= 128;
        m.visible = false; m.matrixAutoUpdate = false; m.updateMatrix(); m.matrixWorldNeedsUpdate = true;
        this.root.add(m); n.mesh = m; n.state = 2;
      });
    }
    return n.state === 2;
  }
  _visit(x, z, size, cx, cz, out) {
    const dx = Math.max(x - cx, 0, cx - x - size), dz = Math.max(z - cz, 0, cz - z - size), d = Math.hypot(dx, dz);
    if (size === ROOT && d > RANGE) return true;
    const n = this._node(x, z, size), ready = this._want(n, d);
    if (size > LEAF && d < size * 1.35) {
      const h = size / 2, tmp = []; let ok = true;
      for (const [a, b] of [[0, 0], [h, 0], [0, h], [h, h]]) ok = this._visit(x + a, z + b, h, cx, cz, tmp) && ok;
      if (ok || !ready) { out.push(...tmp); return ok; } // keep the coarse chunk until every child is ready
    }
    if (ready) out.push(n);
    return ready;
  }
  clear() {
    for (const n of this.nodes.values()) { n.dead = true; if (n.mesh) { this.root.remove(n.mesh); n.mesh.geometry.dispose(); } }
    this.nodes.clear(); this.shown.clear(); this.complete = false;
  }
  update(cx, cz) {
    this.tick = (this.tick || 0) + 1;
    const out = [], c = Math.ceil(RANGE / ROOT), bx = Math.floor(cx / ROOT), bz = Math.floor(cz / ROOT);
    this.complete = true;
    for (let j = -c; j <= c; j++) for (let i = -c; i <= c; i++) if (!this._visit((bx + i) * ROOT, (bz + j) * ROOT, ROOT, cx, cz, out)) this.complete = false;
    const show = new Set(out);
    for (const n of this.shown) if (!show.has(n)) n.mesh.visible = false;
    for (const n of show) n.mesh.visible = true;
    this.shown = show;
    if (this.tick % 30 === 0) for (const [k, n] of this.nodes) if (this.tick - n.used > 60 && n.state !== 1) {
      if (n.mesh) { this.root.remove(n.mesh); n.mesh.geometry.dispose(); }
      n.dead = true; this.nodes.delete(k);
    }
  }
}
