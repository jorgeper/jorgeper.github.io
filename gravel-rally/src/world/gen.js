// Builds the raw geometry of the world: terrain chunks, road ribbon and vegetation placement.
// Pure data in, typed arrays out, so it can run in a worker (see worker.js) or on the main thread.
import { Land } from './terrain-height.js';
import { clamp, hash2, noise2, noise1, smoothstep, lerp, sat } from '../core/util.js';

export const ROAD_CHUNK = 32;       // metres of road per ribbon mesh
export const VEG_TILE = 64;
export const FAR_TILE = 256;       // metres per tile of distant forest
export const GRASS_TILE = 12;         // metres per vegetation tile
export const SPECIES = ['fir0', 'fir1', 'fir2', 'sap0', 'sap1', 'sap2', 'leaf', 'quiver', 'bush0', 'bush1', 'birch0', 'birch1', 'pine0', 'pine1', 'snag', 'acacia', 'fern0', 'fern1', 'shrub0', 'shrub1', 'rock0', 'rock1', 'rock2', 'boulder', 'stump', 'log', 'aloe', 'red0', 'red1', 'red2'];

/** What grows together: how much of the wood round here is birch, and how much tall pine. It changes every few hundred metres. */
export function stand(x, z, o) { const a = noise2(x / 210 + 71.3, z / 210 - 18.7), b = noise2(x / 240 - 33.1, z / 240 + 52.9); o.birch = smoothstep(0.02, 0.30, a); o.pine = smoothstep(-0.02, 0.24, b) * (1 - o.birch); return o; }

/** How wooded a place is, 0..1. */
export function forest(x, z) {
  const big = noise2(x / 520 + 9.1, z / 520 - 3.3), mid = noise2(x / 130 + 1.7, z / 130);
  return smoothstep(-0.38, 0.02, big + 0.35 * mid);
}

export class Gen {
  constructor(seed, opts) { this.land = new Land(seed, opts); this.info = {}; this.W = new Float32Array(4); this.st = {}; }

  /** How wooded a spot is once its place is taken into account: hardly on the pass, not at all in the desert. */
  wood(x, z) { const w = this.land.tour.at(x, z, this.W); return forest(x, z) * (w[0] + 0.92 * w[1] + 0.34 * w[2]); }

  sync(sMin, sMax) { this.land.road.ensure(sMax); this.land.road.trim(sMin); }

  terrain(x0, z0, size, n) {
    const land = this.land, info = this.info, step = size / n, w = n + 3; land.bare = true;        // under a bridge the ground is what counts, not the deck
    const h = new Float32Array(w * w), ed = new Float32Array(w * w);
    for (let j = 0; j < w; j++) for (let i = 0; i < w; i++) {
      const x = x0 + (i - 1) * step, z = z0 + (j - 1) * step;
      let y = land.height(x, z, info);
      // The ribbon mesh covers the road, so the coarse terrain ducks underneath it.
      const e = info.edge;
      if (e < 5.2) y -= 0.75 * smoothstep(5.2, 3.4, e) + (step > 12 ? 1.5 : step > 5 ? 0.8 : 0);
      h[j * w + i] = y; ed[j * w + i] = clamp(e, -8, 60);
    }
    land.bare = false;
    // Regular grid plus a skirt that hides cracks between detail levels.
    const m = n + 1, count = m * m + 4 * m;
    const pos = new Float32Array(count * 3), nor = new Int8Array(count * 4), att = new Float32Array(count * 2);
    let lo = 1e9, hi = -1e9, v = 0;
    const put = (i, j, drop) => {
      const k = (j + 1) * w + i + 1, y = h[k];
      pos[v * 3] = i * step; pos[v * 3 + 1] = y - drop; pos[v * 3 + 2] = j * step;
      const nx = h[k - 1] - h[k + 1], nz = h[k - w] - h[k + w], ny = 2 * step, l = Math.hypot(nx, ny, nz);
      nor[v * 4] = (nx / l) * 127; nor[v * 4 + 1] = (ny / l) * 127; nor[v * 4 + 2] = (nz / l) * 127;
      att[v * 2] = ed[k]; att[v * 2 + 1] = this.wood(x0 + i * step, z0 + j * step);
      if (y < lo) lo = y; if (y > hi) hi = y;
      v++;
    };
    for (let j = 0; j < m; j++) for (let i = 0; i < m; i++) put(i, j, 0);
    const drop = step * 1.6 + 0.4;
    for (let i = 0; i < m; i++) put(i, 0, drop);
    for (let i = 0; i < m; i++) put(i, n, drop);
    for (let i = 0; i < m; i++) put(0, i, drop);
    for (let i = 0; i < m; i++) put(n, i, drop);
    return { pos, nor, att, lo: lo - drop, hi };
  }

  ribbon(s0) {
    const road = this.land.road, land = this.land, rows = ROAD_CHUNK * 2, info = {};
    // Across the road: fine over the driving surface and ditch, coarser up the verge.
    const cols = [];
    for (let i = -15; i <= 15; i++) cols.push([i / 15, 1.0]);
    const F = [1.4, 2.2, 3.2, 4.4, 5.6, 6.0];
    const lats = (hw, deck) => {
      const a = []; if (deck) { const e = hw + 0.35; for (let i = 0; i < F.length; i++) a.push(-e); for (const c of cols) a.push(c[0] * e); for (let i = 0; i < F.length; i++) a.push(e); return a; }
      for (let i = F.length - 1; i >= 0; i--) a.push(-(hw + F[i]));
      for (const c of cols) a.push(c[0] * (hw + 0.8));
      for (let i = 0; i < F.length; i++) a.push(hw + F[i]);
      return a;
    };
    const nc = cols.length + F.length * 2;
    const c0 = road.sample(s0 + ROAD_CHUNK / 2, {}), ox = Math.round(c0.x), oy = Math.round(c0.y), oz = Math.round(c0.z);
    const P = new Float32Array((rows + 3) * nc * 3), A = new Float32Array((rows + 1) * nc * 4), SF = new Uint8Array((rows + 1) * nc * 4), UV = new Float32Array((rows + 1) * nc * 2);
    const r = {};
    for (let j = -1; j <= rows + 1; j++) {
      const s = s0 + j * 0.5;
      road.sample(s, r);
      const deck = r.sg && r.sg.type === 'bridge' && s >= r.sg.a && s <= r.sg.b, L = lats(r.hw, deck), cx = Math.cos(r.th), sx = Math.sin(r.th);
      for (let i = 0; i < nc; i++) {
        const lat = L[i], x = r.x + cx * lat, z = r.z - sx * lat;
        r.lat = lat; r.avgY = r.y;
        let y = land._shape(x, z, r, info, false);
        if (info.edge > 2.2) y = land.height(x, z);
        if (deck) { if (i < F.length || i >= nc - F.length) y -= 0.32; } else if (i === 0 || i === nc - 1) y -= 1.0; else if (info.edge > 2) y += 0.015;
        const water = info.depth;
        if (water > 0) y += water;                          // the mesh follows the water surface
        const k = ((j + 1) * nc + i) * 3;
        P[k] = x - ox; P[k + 1] = y - oy; P[k + 2] = z - oz;
        if (j >= 0 && j <= rows) {
          const q = (j * nc + i) * 4;
          SF[q] = r.sf; SF[q + 1] = r.sw * 255; SF[q + 2] = r.roof * 255; SF[q + 3] = deck ? 255 : 0;
          A[q] = lat; A[q + 1] = r.hw; A[q + 2] = r.mud; A[q + 3] = clamp(water, -0.5, 1);
          UV[(j * nc + i) * 2] = (((s0 % 1024) + 1024) % 1024) + j * 0.5; UV[(j * nc + i) * 2 + 1] = this.wood(x, z);
        }
      }
    }
    const pos = P.slice(nc * 3, nc * 3 + (rows + 1) * nc * 3), nor = new Int8Array((rows + 1) * nc * 4);
    for (let j = 0; j <= rows; j++) for (let i = 0; i < nc; i++) {
      const k = (j + 1) * nc + i, a = (i > 0 ? k - 1 : k) * 3, b = (i < nc - 1 ? k + 1 : k) * 3, c = (k - nc) * 3, d = (k + nc) * 3;
      const ux = P[b] - P[a], uy = P[b + 1] - P[a + 1], uz = P[b + 2] - P[a + 2];
      const vx = P[d] - P[c], vy = P[d + 1] - P[c + 1], vz = P[d + 2] - P[c + 2];
      let nx = vy * uz - vz * uy, ny = vz * ux - vx * uz, nz = vx * uy - vy * ux;
      const l = (Math.hypot(nx, ny, nz) || 1) * Math.sign(ny || 1);
      const q = (j * nc + i) * 4;
      nor[q] = (nx / l) * 127; nor[q + 1] = (ny / l) * 127; nor[q + 2] = (nz / l) * 127;
    }
    return { pos, nor, att: A, surf: SF, uv: UV, nc, rows, ox, oy, oz };
  }

  /** Plants, rocks and logs for one tile. Returns per-species arrays of x,y,z,scale,rotation,tint. */
  vegetation(tx, tz) {
    const T = VEG_TILE, land = this.land, info = {}, out = {};
    const add = (sp, x, y, z, sc, rot, tint) => (out[sp] || (out[sp] = [])).push(x - tx * T, y, z - tz * T, sc, rot, tint);
    const H = (i, k) => hash2(tx * 131 + i, tz * 97 + k * 7, k);
    // Big trees on a jittered grid, so trunks never stand on top of each other.
    const G = 4.6, n = Math.floor(T / G);
    for (let j = 0; j < n; j++) for (let i = 0; i < n; i++) {
      const id = j * n + i, x = tx * T + (i + 0.12 + 0.76 * H(id, 1)) * (T / n), z = tz * T + (j + 0.12 + 0.76 * H(id, 2)) * (T / n);
      const f = this.wood(x, z), [, aut, pass, des] = this.W;
      const y = land.height(x, z, info), e = info.edge;
      if (e < 3.1 || !this.free(x, z, info) || (H(id, 13) > 0.10 && this.view(x, z, info))) continue;
      if (des > H(id, 11)) { // quiver trees in loose groves, dry bushes nearly everywhere
        const sl = Math.abs(land.natural(x + 2, z) - land.natural(x - 2, z)) / 4 + Math.abs(land.natural(x, z + 2) - land.natural(x, z - 2)) / 4; if (sl > 0.7) continue;
        const grove = smoothstep(0.0, 0.5, noise2(x / 90 + 4, z / 90)), u = H(id, 4), k = lerp(0.65, 1.3, H(id, 8));
        const ac = smoothstep(0.02, 0.34, noise2(x / 120 - 21, z / 120 + 7)); if (u < 0.016 * ac && e > 6.5) { add('acacia', x, y - 0.1, z, lerp(0.8, 1.35, H(id, 8)), H(id, 9) * 6.283, H(id, 10)); continue; } if (u > 0.9955 && e > 5) { add('snag', x, y - 0.1, z, lerp(0.45, 0.8, H(id, 8)), H(id, 9) * 6.283, H(id, 10)); continue; }
        if (u < 0.012 + 0.075 * grove * (1 - ac) && e > 4) add('quiver', x, y - 0.1, z, k, H(id, 9) * 6.283, H(id, 10));
        else if (u < 0.17 + 0.22 * smoothstep(-0.1, 0.5, noise2(x / 26, z / 26 + 9))) add(H(id, 6) < 0.5 ? 'bush0' : 'bush1', x, y - 0.05, z, k * (e < 5 ? 0.8 : 1.15), H(id, 9) * 6.283, H(id, 10));
        continue;
      }
      const clear = smoothstep(2.6, 9, e + 4 * H(id, 3));
      const alt = Math.abs(x - land.axisX(z));
      const slope = Math.abs(land.natural(x + 2, z) - land.natural(x - 2, z)) / 4 + Math.abs(land.natural(x, z + 2) - land.natural(x, z - 2)) / 4;
      if (slope > 0.95) continue;
      let p = f * (0.55 + 0.4 * clear) * clear;
      const lone = (0.018 + 0.04 * noise2(x / 40, z / 40)) * (1 - 0.6 * pass);
      p = Math.max(p, lone * smoothstep(3.4, 5, e));
      if (H(id, 4) > p) continue;
      const u = H(id, 5), birch = smoothstep(0.12, 0.42, noise2(x / 190 + 40, z / 190)) * (1 - smoothstep(300, 700, alt));
      const edgeTree = e < 12;
      let sp; const st = stand(x, z, this.st), m = H(id, 14), low = 1 - smoothstep(260, 560, alt);
      if (m < 0.012 + 0.03 * pass) sp = 'snag';
      else if (m < 0.86 * st.birch * low * (1 - 0.8 * pass)) sp = H(id, 7) < 0.62 ? 'birch0' : 'birch1';
      else if (m < 0.84 * st.pine * (1 - 0.55 * aut) * (1 - smoothstep(500, 900, alt))) sp = edgeTree || H(id, 7) < 0.3 ? 'pine1' : 'pine0';
      else if (H(id, 6) < Math.max(birch * 0.62 * (1 - pass), aut * 0.8)) sp = 'leaf';
      else if (edgeTree && u < 0.42) sp = 'sap' + ((H(id, 7) * 3) | 0);
      else if (u < 0.16) sp = 'sap' + ((H(id, 7) * 3) | 0);
      else sp = 'fir' + (u < 0.62 ? 0 : u < 0.9 ? 1 : 2);
      const sc = lerp(0.78, 1.28, H(id, 8)) * (sp[0] === 's' ? 1.25 : 1);
      add(sp, x, y - 0.12, z, sc, H(id, 9) * 6.283, H(id, 10));
    }
    // Undergrowth and rocks, thicker near the road where they can be seen.
    const G2 = 2.0, n2 = T / G2;
    for (let j = 0; j < n2; j++) for (let i = 0; i < n2; i++) {
      const id = 500 + j * n2 + i, x = tx * T + (i + H(id, 1)) * G2, z = tz * T + (j + H(id, 2)) * G2;
      const y = land.height(x, z, info), e = info.edge;
      if (e < 1.9 || e > 46 || !this.free(x, z, info)) continue;
      const f = this.wood(x, z), [, , pass, des] = this.W; if (pass > 0.15 && e < 22 && this.sheer(x, z, y)) continue; const u = H(id, 3), clump = noise2(x / 9, z / 9);
      const rot = H(id, 5) * 6.283, tint = H(id, 6), k = H(id, 4);
      if (des > H(id, 11)) {
        const v = u + 0.012 * clump;
        if (v > 0.985 && e > 2.6) add(k < 0.45 ? 'red0' : k < 0.7 ? 'red1' : 'red2', x, y - 0.12, z, lerp(0.3, 1.35, H(id, 7) ** 1.6), rot, tint);
        else if (v < 0.004 && e > 3) add('aloe', x, y - 0.06, z, lerp(0.6, 1.25, H(id, 7)), rot, tint);
        else if (v > 0.05 && v < 0.0515 && e > 5) add('log', x, y + 0.02, z, lerp(0.7, 1.1, H(id, 7)), rot, tint);
        continue;
      }
      if (pass > H(id, 12)) { // scree instead of undergrowth
        if (u > 0.90 && u < 0.945) add(['rock0', 'rock1', 'rock2'][(k * 3) | 0], x, y - 0.12, z, lerp(0.5, 2.1, H(id, 7) ** 2), rot, tint);
        else if (u > 0.945 && u < 0.955 && e > 3) add('boulder', x, y - 0.3, z, lerp(0.4, 1.5, H(id, 7)), rot, tint);
        else if (u > 0.985 && e > 2.4) add(k < 0.5 ? 'shrub0' : 'shrub1', x, y - 0.05, z, lerp(0.8, 1.5, H(id, 7)), rot, tint);
        continue;
      }
      if (u < 0.30 * f * smoothstep(-0.1, 0.45, clump)) add(k < 0.5 ? 'fern0' : 'fern1', x, y - 0.03, z, lerp(0.8, 1.7, H(id, 7)), rot, tint);
      else if (u > 0.955 - 0.06 * smoothstep(0, 0.5, -clump) && e > 2.4) add(k < 0.5 ? 'shrub0' : 'shrub1', x, y - 0.05, z, lerp(1.0, 2.1, H(id, 7)), rot, tint);
      else if (u > 0.915 && u < 0.932) add(['rock0', 'rock1', 'rock2'][(k * 3) | 0], x, y - 0.1, z, lerp(0.5, 1.5, H(id, 7) ** 2), rot, tint);
      else if (u > 0.932 && u < 0.9345 && e > 3) add('boulder', x, y - 0.25, z, lerp(0.35, 0.95, H(id, 7)), rot, tint);
      else if (u > 0.9345 && u < 0.938 && f > 0.4 && e > 2.8) add('stump', x, y - 0.05, z, lerp(0.7, 1.2, H(id, 7)), rot, tint);
      else if (u > 0.938 && u < 0.9395 && f > 0.5 && e > 6) add('log', x, y + 0.05, z, lerp(0.8, 1.3, H(id, 7)), rot, tint);
    }
    const res = {};
    for (const k in out) res[k] = new Float32Array(out[k]);
    return res;
  }

  /** Between the road and something worth seeing: kept open, but for a tree here and there. */
  view(x, z, info) {
    for (const o of this.land.road.shapes) { const g = o.g, d = info.s - g.s; if (info.edge > 60 || info.lat * g.side < 0 || Math.abs(d) > (o.kind === 'lake' ? o.r * 0.95 : 46)) continue; if (Math.hypot(x - o.x, z - o.z) < o.r * 1.5 || info.edge < 13) return true; }
    return false;
  }

  /** Room for a plant: not in a lake or a building, not under a bridge, not on a tunnel's roof or a canyon wall. */
  free(x, z, info) {
    if (this.land.road.shapes.length && this.land.taken(x, z)) return false; const g = info.sg; if (!g) return true; const e = info.edge, s = info.s;
    if (s < g.a - 6 || s > g.b + 6) return true; return g.type === 'bridge' ? e > 3.2 : g.type === 'tunnel' ? e > 7 : g.type === 'canyon' ? e < 2.6 || e > 12 : g.type === 'cliff' ? !(info.lat * g.side > 0 && e > 1.4 && e < 13) : true;
  }

  /** Rock faces cut for the road: nothing takes root on them. */
  sheer(x, z, y) { return Math.abs(this.land.height(x + 0.8, z) - y) + Math.abs(this.land.height(x, z + 0.8) - y) > 0.72; }

  /** Distant forest: x,y,z,scale,rotation,tint,species for one big tile. */
  farForest(tx, tz) {
    const T = FAR_TILE, land = this.land, info = {}, a = [], n = 25, G = T / n;
    for (let j = 0; j < n; j++) for (let i = 0; i < n; i++) {
      const h = (k) => hash2(tx * 311 + j * n + i, tz * 173 + k * 11, k + 40), x = tx * T + (i + h(1)) * G, z = tz * T + (j + h(2)) * G;
      const f = this.wood(x, z), [, aut, pass, des] = this.W; if (h(3) > f * 0.97 + 0.03 || des > 0.5) continue;
      const alt = Math.abs(x - land.axisX(z)); if (alt > 2600) continue;
      const y = land.height(x, z, info); if (info.edge < 9 || !this.free(x, z, info)) continue;
      const sl = Math.abs(land.natural(x + 4, z) - land.natural(x - 4, z)) / 8 + Math.abs(land.natural(x, z + 4) - land.natural(x, z - 4)) / 8;
      if (sl > 0.85 || y > 330 + 60 * h(4) - 90 * pass) continue;
      const birch = smoothstep(0.12, 0.42, noise2(x / 190 + 40, z / 190)) * (1 - smoothstep(300, 700, alt)), u = h(6), st = stand(x, z, this.st), m = h(10); let grown = -1; if (m < 0.86 * st.birch * (1 - smoothstep(260, 560, alt)) * (1 - 0.8 * pass)) grown = u < 0.62 ? 10 : 11; else if (m < 0.84 * st.pine * (1 - 0.55 * aut) * (1 - smoothstep(500, 900, alt))) grown = u < 0.7 ? 12 : 13;
      a.push(x - tx * T, y - 0.3, z - tz * T, lerp(0.95, 1.5, h(5)), h(7) * 6.283, h(8), grown >= 0 ? grown : h(9) < Math.max(birch * 0.6 * (1 - pass), aut * 0.78) ? 6 : u < 0.6 ? 0 : u < 0.85 ? 1 : u < 0.93 ? 2 : 3);
    }
    return new Float32Array(a);
  }

  /** Grass tufts for one small tile: x,y,z,height,rotation,kind. */
  grass(gx, gz, T, count) {
    const land = this.land, info = {}, a = [];
    for (let i = 0; i < count; i++) {
      const x = gx * T + hash2(gx * 37 + i, gz, 21) * T, z = gz * T + hash2(gx, gz * 41 + i, 22) * T;
      const y = land.height(x, z, info), e = info.edge;
      if (e < 0.55) { if (info.sf === 6 && info.sw > 0.6 && Math.abs(info.lat) < 0.42 && !info.roof && this.land.road.pt(info.s).sn < 0.5 && hash2(gx * 17 + i, gz * 13, 23) < 0.85) a.push(x - gx * T, y - 0.03, z - gz * T, 0.42 + 0.3 * hash2(i, gx + gz * 3, 24), hash2(i, gz * 5 + gx, 25) * 6.283, hash2(i, gz + gx * 7, 26)); continue; }
      if (!this.free(x, z, info)) continue; const f = this.wood(x, z), [, , pass, des] = this.W; if (pass > 0.15 && e < 22 && this.sheer(x, z, y)) continue; const c = noise2(x / 5.5, z / 5.5) + 0.5 * noise2(x / 1.7, z / 1.7);
      const u = hash2(gx * 17 + i, gz * 13, 23);
      const verge = smoothstep(0.5, 1.4, e) * (1 - smoothstep(3.5, 9, e));
      const dens = (lerp(0.95, 0.30, f) * smoothstep(-0.75, 0.25, c) + verge * 0.55) * (1 - 0.6 * pass) * (1 - des) + des * 0.30 * smoothstep(0.25, 0.75, c);
      if (u > dens) continue;
      const tall = lerp(0.6, 1.25, hash2(i, gx + gz * 3, 24)) * lerp(1.1, 0.75, f) * (0.72 + 0.4 * smoothstep(0.6, 3, e)) * (1 + 0.3 * c);
      a.push(x - gx * T, y - 0.03, z - gz * T, tall, hash2(i, gz * 5 + gx, 25) * 6.283, hash2(i, gz + gx * 7, 26));
    }
    return new Float32Array(a);
  }
}
