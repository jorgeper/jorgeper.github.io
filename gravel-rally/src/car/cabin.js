// The inside of the car and the two people in it. They are sculpted by tools/build-crew.mjs; here they are dressed, belted in
// and brought to life: hands stay on the wheel and reach for the gear lever, heads fight the bumps and look into the slide,
// and the co-driver reads the notes.
import * as THREE from 'three';
import { mergeGeometries } from '../core/merge.js';
import { patch, rep, NOISE } from '../render/shared.js';
import { shiny } from './glass.js';
import { clamp, damp, lerp, sat } from '../core/util.js';

const V = (x = 0, y = 0, z = 0) => new THREE.Vector3(x, y, z), L1 = 0.285, L2 = 0.262;

/** Names on helmets and overalls, four rows of white text on nothing. */
let words = null; const lettering = () => { if (words) return words; const c = document.createElement('canvas'); c.width = 512; c.height = 256; const g = c.getContext('2d'); g.fillStyle = '#000'; g.fillRect(0, 0, 512, 256); g.fillStyle = '#fff'; g.textAlign = 'center'; g.textBaseline = 'middle'; ['NORTHLINE', 'TARN', 'HALDEN LAMPS', 'GRAVEL RALLY'].forEach((t, i) => { g.font = `italic 900 ${i > 1 ? 42 : 54}px "Arial Black", Arial, sans-serif`; g.fillText(t, 256, i * 64 + 34, 490); }); words = new THREE.CanvasTexture(c); words.anisotropy = 4; return words; };
const WORD = /* glsl */`uniform sampler2D tWords; float word(vec2 p, vec2 c, float w, float row){ vec2 q = (p-c)/vec2(w,w*.125)+.5; if(q.x < 0. || q.x > 1. || q.y < 0. || q.y > 1.) return 0.; return texture2D(tWords,vec2(q.x,1.-(row+1.-q.y)*.25)).r; }`;
const objPos = (sh) => { sh.vertexShader = rep(sh.vertexShader, '#include <common>', '#include <common>\nvarying vec3 vOP, vON;'); sh.vertexShader = rep(sh.vertexShader, '#include <begin_vertex>', '#include <begin_vertex>\nvOP = position; vON = normal;'); };

/** Crash helmet paint: four designs from the same few stripes. */
function helmetMat(S, design, cols) {
  const m = new THREE.MeshStandardMaterial({ roughness: 0.16, metalness: 0 }), u = { tWords: { value: lettering() }, uH: { value: cols.map((c) => new THREE.Color(c)) }, uDust: S.uDust, uDustCol: S.uDustCol };
  shiny(m, S, 'helmet', { f0: 0.05, strength: 0.75, lod: 0.8 });
  return patch(m, 'helmet' + design, (sh) => { objPos(sh); Object.assign(sh.uniforms, u); let f = rep(sh.fragmentShader, '#include <common>', '#include <common>\nvarying vec3 vOP, vON; uniform vec3 uH[4]; uniform float uDust; uniform vec3 uDustCol;\n' + NOISE + WORD);
    const D = [`float a = abs(p.x); c = mix(c,uH[1],bandS(a,.0,.017)); c = mix(c,uH[2],bandS(a,.019,.029)); c = mix(c,uH[3],bandS(a,.031,.037)); float y = p.y+.030-.30*p.z*p.z*8.+.12*p.z; c = mix(c,uH[1],bandS(y,-.030,-.004)*sd); c = mix(c,uH[2],bandS(y,-.001,.013)*sd); c = mix(c,uH[3],bandS(y,.016,.023)*sd);`,
      `float y = p.y-.045+.55*p.z; c = mix(c,uH[1],edgeS(y,.016)); c = mix(c,uH[2],bandS(y,-.004,.012)); float a = abs(p.x); c = mix(c,uH[1],bandS(a,.022,.034)*edgeS(-y,-.016)); c = mix(c,uH[3],edgeS(-p.y,.070));`,
      `float y = p.y+.010-.85*p.z; float k = fract(y*9.); c = mix(c,uH[1],edgeS(-y,-.03)); c = mix(c,uH[2],bandS(y,.012,.030)); c = mix(c,uH[3],bandS(y,-.046,-.034)+bandS(y,-.024,-.018));`,
      `float r = length(p.xz-vec2(0.,-.02)); c = mix(c,uH[1],edgeS(p.y,.052)*edgeS(-r,-.105)); c = mix(c,uH[2],bandS(p.y,.040,.050)); float zg = abs(fract(p.z*14.+p.x*2.)-.5)*.024; c = mix(c,uH[3],bandS(p.y+zg,-.012,.004)*sd);`][design];
    f = rep(f, '#include <map_fragment>', `vec3 p = vOP, c = uH[0]; float pw = max(length(fwidth(p)),.0006), sd = smoothstep(.055,.075,abs(p.x));
      #define edgeS(x,e) smoothstep(e-pw,e+pw,x)
      #define bandS(x,a,b) (smoothstep(a-pw,a+pw,x)*(1.-smoothstep(b-pw,b+pw,x)))
      ${D} { vec2 q = vec2(p.z*(p.x > 0. ? -1. : 1.),p.y); float w = word(q,vec2(p.x > 0. ? .030 : -.030,.072),.115,${design % 2 ? '1.' : '0.'})*step(.05,abs(p.x)); c = mix(c,dot(c,vec3(.33)) > .3 ? vec3(.02,.03,.06) : vec3(.9),w); }
      if(dot(normalize(p-vec3(0.,.0,.0)),normalize(vON)) < .1) c = vec3(.03); c = mix(c,vec3(.02),bandS(p.y,-.135,-.111)); c = mix(c,uDustCol,uDust*.35*(.4+.9*fbm2(p.zy*22.+p.x*9.))); diffuseColor.rgb = c;`);
    sh.fragmentShader = f; });
}
/** Dark mirrored visor with a printed strip across the top. */
function visorMat(S, tint) { const m = new THREE.MeshStandardMaterial({ color: 0x050607, roughness: 0.04, metalness: 0.0 });
  return patch(m, 'visor', (sh) => { objPos(sh); Object.assign(sh.uniforms, { tWords: { value: lettering() }, tCube: S.tCube, uCube: S.uCube, uTintV: { value: new THREE.Color(tint) } }); let f = rep(sh.fragmentShader, '#include <common>', '#include <common>\nvarying vec3 vOP, vON; uniform vec3 uTintV; uniform samplerCube tCube; uniform float uCube;\n' + WORD);
    f = rep(f, '#include <map_fragment>', 'float strip = smoothstep(.0305,.0315,vOP.y+vOP.x*vOP.x*.9); diffuseColor.rgb = mix(diffuseColor.rgb,vec3(.03,.05,.10),strip); diffuseColor.rgb = mix(diffuseColor.rgb,vec3(.85),strip*word(vec2(vOP.x,vOP.y+vOP.x*vOP.x*.9),vec2(0.,.0405),.135,0.));');
    f = rep(f, '#include <opaque_fragment>', '{ vec3 V = normalize(vViewPosition), rw = inverseTransformDirection(reflect(-V,normal),viewMatrix); float c = abs(dot(normal,V)), fr = .16+.84*pow(1.-c,4.); vec3 film = mix(uTintV,uTintV.gbr,smoothstep(.35,.95,c)); if(uCube > .5) outgoingLight += textureLod(tCube,vec3(-rw.x,rw.yz),.4).rgb*fr*mix(film,vec3(1.),pow(1.-c,3.))*(1.-strip*.7); }\n#include <opaque_fragment>'); sh.fragmentShader = f; }); }
/** Fireproof overalls: main colour, side panels and yoke, trim, straps over the chest, a weave you can see close up. */
function suitMat(S, cols, straps) { const m = new THREE.MeshStandardMaterial({ roughness: 0.86, metalness: 0 });
  return patch(m, 'suit' + (straps ? 1 : 0), (sh) => { objPos(sh); Object.assign(sh.uniforms, { tWords: { value: lettering() }, uC: { value: cols.map((c) => new THREE.Color(c)) }, uDust: S.uDust, uDustCol: S.uDustCol }); let f = rep(sh.fragmentShader, '#include <common>', '#include <common>\nvarying vec3 vOP, vON; uniform vec3 uC[4]; uniform float uDust; uniform vec3 uDustCol;\n' + NOISE + WORD);
    f = rep(f, '#include <map_fragment>', straps ? /* glsl */`vec3 p = vOP, c = uC[0]; float X = abs(p.x), pw = max(length(fwidth(p)),.0007), zz = p.z+.10*p.y;
      c = mix(c,uC[1],smoothstep(-pw,pw,p.y-.392+.30*X)); c = mix(c,uC[2],(1.-smoothstep(.006-pw,.006+pw,abs(p.y-.386+.30*X)))); c = mix(c,uC[1],smoothstep(.128-pw,.128+pw,X)*step(p.y,.34)); if(vON.z > .2) c = mix(c,uC[3],word(p.xy*vec2(1.,1.),vec2(.0,.352),.13,0.)*step(.0,p.z));
      float t = (p.y-.10)/.36, cx = .012+.066*smoothstep(0.,.62,t)+.006*t, st = max(abs(X-cx)-.0235,.095-p.y), lp = max(abs(p.y-.088+.34*X)-.0235,.01-X), s = (1.-smoothstep(-pw,pw,min(st,lp)))*step(-.04,zz); float ed = smoothstep(.0045,.003,abs(min(st,lp)+.006));
      c = mix(c,mix(vec3(.55,.03,.03),vec3(.62,.60,.55),ed*.5)*(.85+.3*step(.5,fract((p.x+p.y)*260.))),s); if(length(vec2(p.x,p.y-.092)) < .036 && zz > .12) c = length(vec2(p.x,p.y-.092)) < .026 ? vec3(.45,.03,.03) : vec3(.42); if(p.y > .50) c = uC[2];`
      : /* glsl */`vec3 p = vOP, c = uC[0]; float pw = max(length(fwidth(p)),.0007); float k = abs(p.y)-.017; c = mix(c,uC[1],1.-smoothstep(-pw,pw,k)); c = mix(c,uC[2],1.-smoothstep(.0035-pw,.0035+pw,abs(k)));`);
    f = f.replace('#include <roughnessmap_fragment>', '#include <roughnessmap_fragment>\n { float wv = pw < .0012 ? .5+.5*sin(p.x*3600.)*sin(p.y*3600.+p.z*3600.) : .5; c *= .90+.2*wv; c = mix(c,uDustCol*.8,uDust*.35*fbm2(p.zy*14.+p.x*7.)); diffuseColor.rgb = c; }'); sh.fragmentShader = f; }); }

const LOOK = { mk2: [{ helmet: [0, ['#ebe9e2', '#14284f', '#3b93cf', '#cf2a2a']], suit: ['#e4e1d8', '#1b3566', '#cf2a2a', '#14284f'], visor: '#5a86c8', peak: 1 }, { helmet: [1, ['#c22626', '#f0ede6', '#e8b21c', '#17181b']], suit: ['#1b3566', '#e4e1d8', '#cf2a2a', '#e4e1d8'], visor: '#c99a3e', peak: 1 }],
  wrc: [{ helmet: [2, ['#0f2f74', '#f1efe9', '#ff5a14', '#7fc4ee']], suit: ['#10295e', '#f1efe9', '#ff5a14', '#f1efe9'], visor: '#e0803a' }, { helmet: [3, ['#f1efe9', '#ff5a14', '#10295e', '#10295e']], suit: ['#10295e', '#ff5a14', '#f1efe9', '#f1efe9'], visor: '#4a90d8' }] };

/** Turn two bones so that they reach from S to T, elbow towards pole. */
const _d = V(), _p = V(), _e = V(), _x = V(), _y = V(), _z = V(), _m = new THREE.Matrix4();
function aim(o, a, b, up) { _z.copy(b).sub(a).normalize(); _x.crossVectors(up, _z).normalize(); _y.crossVectors(_z, _x); o.quaternion.setFromRotationMatrix(_m.makeBasis(_x, _y, _z)); o.position.copy(a); }
function reach(S, T, pole, arm) { _d.copy(T).sub(S); let l = _d.length(); _d.multiplyScalar(1 / l); l = Math.min(l, L1 + L2 - 0.004); const a = (L1 * L1 - L2 * L2 + l * l) / (2 * l), h = Math.sqrt(Math.max(0, L1 * L1 - a * a)); _p.copy(pole).addScaledVector(_d, -pole.dot(_d)).normalize(); _e.copy(S).addScaledVector(_d, a).addScaledVector(_p, h); const e = arm.e.copy(_e); aim(arm.up, S, e, UP); aim(arm.fore, e, T, UP); }
const UP = V(0, 1, 0);

export class Cabin {
  /** m: the CarModel this belongs to. parts: {name: geometry}. lite: draw it, but keep it cheap. */
  constructor(m, parts, lite) {
    const { bx, tube } = m.constructor, M = m.m, S = m.S, w = m.spec.id === 'wrc', k = w ? 0.04 : 0, add = (g, mat, p, shadow = false) => { const o = m._add(g, mat, p); o.castShadow = shadow; if (!p) this.fit.push(o); return o; }; this.m = m; this.t = 0; this.fit = [];
    // Roll cage, dash, floor
    const c = [], hx = 0.545 + k * 1.2, fy = 0.46, top = 1.325 + k, zb = -0.42;
    for (const s of [1, -1]) c.push(tube([[s * (hx + 0.08), fy, 0.62], [s * (hx + 0.06), 0.93, 0.56], [s * (hx - 0.09), top - 0.03, 0.02], [s * (hx - 0.08), top, zb]], 0.019), tube([[s * (hx - 0.09), top - 0.02, zb], [s * (hx + 0.02), 0.95, -1.08], [s * (hx + 0.02), fy + 0.15, -1.3]], 0.018), tube([[s * (hx + 0.07), 0.80, 0.52], [s * (hx + 0.07), 0.56, -0.40]], 0.016), tube([[s * (hx + 0.07), 0.56, 0.54], [s * (hx + 0.07), 0.80, -0.40]], 0.016));
    c.push(tube([[hx + 0.05, fy, zb], [hx + 0.03, 0.95, zb], [hx - 0.1, top, zb], [-hx + 0.1, top, zb], [-hx - 0.03, 0.95, zb], [-hx - 0.05, fy, zb]], 0.019), tube([[hx - 0.10, top - 0.035, 0.02], [-hx + 0.10, top - 0.035, 0.02]], 0.017), tube([[hx - 0.1, top - 0.02, zb], [-hx, 0.62, zb]], 0.016), tube([[hx, 0.95, -1.08], [-hx + 0.1, top - 0.03, zb]], 0.015), tube([[hx, 0.93, zb - 0.02], [-hx, 0.93, zb - 0.02]], 0.016));
    add(mergeGeometries(c), M.cage, undefined, true); add(mergeGeometries([[hx - 0.09, top - 0.06, -0.14], [-hx + 0.09, top - 0.06, -0.14]].map(([x, y, z]) => bx(0.05, 0.05, 0.30, x, y, z, 0.02))), M.seat);
    const dz = w ? 0.60 : 0.47, dy = w ? 0.875 : 0.855; this._dash(add, bx, w, dy, dz, lite);
    // Fire extinguisher and spare wheel
    add(mergeGeometries([new THREE.CylinderGeometry(0.055, 0.055, 0.30, 14).rotateZ(Math.PI / 2).translate(0.0, 0.52, -0.66), new THREE.SphereGeometry(0.055, 12, 8).translate(0.15, 0.52, -0.66)]), M.red); add(mergeGeometries([new THREE.TorusGeometry(0.225, 0.085, 10, 28).rotateX(Math.PI / 2 - 0.25).translate(0, 0.66, -1.12)]), M.rubber); add(new THREE.CylinderGeometry(0.15, 0.15, 0.10, 20).rotateX(-0.25).translate(0, 0.66, -1.12), M.steel);
    // Gear lever and handbrake between the seats
    this.lever = new THREE.Group(); this.lever.position.set(0.03, 0.48, w ? 0.20 : 0.10); m.body.add(this.lever); this.levH = w ? 0.40 : 0.26; add(mergeGeometries([new THREE.CylinderGeometry(0.007, 0.010, this.levH, 8).translate(0, this.levH / 2, 0), new THREE.SphereGeometry(0.024, 12, 10).translate(0, this.levH, 0)]), M.steel, this.lever);
    this.brake = new THREE.Group(); this.brake.position.set(-0.02, 0.48, w ? 0.08 : -0.06); m.body.add(this.brake); add(mergeGeometries([new THREE.CylinderGeometry(0.009, 0.011, 0.30, 8).translate(0, 0.15, 0), new THREE.CylinderGeometry(0.015, 0.015, 0.10, 10).translate(0, 0.30, 0)]), M.red, this.brake);
    this.fit.push(this.lever, this.brake); this.people = [1, -1].map((s) => this._person(s, parts, LOOK[w ? 'wrc' : 'mk2'][s > 0 ? 0 : 1], add, tube, bx, lite));
  }

  _dash(add, bx, w, y, z, lite) {
    const M = this.m.m, S = this.m.S, W = w ? 1.26 : 1.18; add(mergeGeometries([bx(W, 0.10, 0.26, 0, y, z, 0.035), bx(W - 0.1, 0.20, 0.10, 0, y - 0.13, z + 0.03, 0.03), bx(0.34, 0.09, 0.16, 0.33, y + 0.055, z - 0.05, 0.03), bx(0.16, 0.20, 0.62, 0, 0.51, 0.16, 0.03)]), M.dark);
    // Clocks in front of the driver, trip meter in front of the notes; they glow after dark.
    const c = document.createElement('canvas'); c.width = 512; c.height = 128; const g = c.getContext('2d'); g.fillStyle = '#050607'; g.fillRect(0, 0, 512, 128); const dial = (x, r, n, red, col = '#e9efe9') => { g.strokeStyle = '#333'; g.lineWidth = 3; g.beginPath(); g.arc(x, 64, r, 0, 7); g.stroke(); for (let i = 0; i <= n; i++) { const a = 2.36 + (i / n) * 4.71; g.strokeStyle = i / n > red ? '#ff3b26' : col; g.lineWidth = i % 2 ? 1.5 : 3; g.beginPath(); g.moveTo(x + Math.cos(a) * r * 0.78, 64 + Math.sin(a) * r * 0.78); g.lineTo(x + Math.cos(a) * r * 0.93, 64 + Math.sin(a) * r * 0.93); g.stroke(); } g.strokeStyle = '#ff5a2e'; g.lineWidth = 3; g.beginPath(); g.moveTo(x, 64); g.lineTo(x + Math.cos(2.4 + 2.6) * r * 0.8, 64 + Math.sin(2.4 + 2.6) * r * 0.8); g.stroke(); };
    dial(70, 56, 18, 0.8); dial(190, 50, 14, 2); g.fillStyle = '#0a1a12'; g.fillRect(262, 18, 230, 92); g.fillStyle = '#7dffa8'; g.font = 'bold 54px "Courier New", monospace'; g.fillText('12.48', 284, 62); g.font = 'bold 30px "Courier New", monospace'; g.fillText('RM 03  4L', 284, 98);
    const t = new THREE.CanvasTexture(c); t.colorSpace = THREE.SRGBColorSpace; t.anisotropy = 4; const mk = () => { const q = new THREE.MeshStandardMaterial({ map: t, emissiveMap: t, emissive: 0xffffff, emissiveIntensity: 0.6, roughness: 0.25 }); return this.m.constructor.mark(q); }; this.dials = mk(); void S; void lite;
    const pl = (x0, x1, ww, hh, x, yy, zz) => { const p = new THREE.PlaneGeometry(ww, hh); const u = p.attributes.uv; for (let i = 0; i < 4; i++) u.setX(i, u.getX(i) > 0.5 ? x1 : x0); p.rotateY(Math.PI); p.rotateX(0.18); p.translate(x, yy, zz); return p; };
    add(mergeGeometries([pl(0, 0.5, 0.26, 0.13, 0.33, y + 0.045, z - 0.137), pl(0.5, 1, 0.20, 0.10, -0.30, y + 0.0, z - 0.137)]), this.dials);
  }

  _person(s, P, look, add, tube, bx, lite) {
    const m = this.m, M = m.m, S = m.S, x = s * 0.33, z = -0.22; const seat = new THREE.Group(); seat.position.set(x, 0.62, z); m.body.add(seat); add(P.seat, M.seat, seat);
    const g = new THREE.Group(); g.position.set(x, 0.62, z); m.body.add(g); const mark = m.constructor.mark, suit = mark(suitMat(S, look.suit, true)), sleeve = mark(suitMat(S, look.suit, false)), hel = mark(helmetMat(S, ...look.helmet)), black = M.glove;
    add(P.torso, suit, g, true); add(P.hans, M.carbon, g); add(P.legs, sleeve, seat);
    const head = new THREE.Group(); head.position.set(0, 0.60, -0.055); g.add(head); add(P.helmet, hel, head, true); add(P.visor, mark(visorMat(S, look.visor)), head); if (look.peak) add(P.peak, black, head); if (!lite) add(P.face, black, head);
    // Intercom lead from the helmet to the cage
    if (!lite) add(tube([[s * -0.11, -0.05, -0.02], [s * -0.17, -0.14, -0.08], [s * -0.16, -0.10, -0.18]], 0.0035), black, head);
    const arms = [1, -1].map((t) => { const a = { t, S: V(t * 0.172, 0.395, -0.048), T: V(), e: V(), up: new THREE.Group(), fore: new THREE.Group(), hand: new THREE.Group() }; g.add(a.up, a.fore, a.hand); add(P.upper, sleeve, a.up, !lite); add(P.fore, sleeve, a.fore); add(t > 0 ? P.glove : P.gloveR, black, a.hand); return a; });
    const o = { s, g, seat, head, arms, r: V(), v: V(), look: 0, down: 0, nod: 0, next: 1, side: 1 };
    if (s > 0) {
      this.rim = new THREE.Group(); this.rim.position.set(0, 0.245, 0.40); this.rim.rotation.x = 0.35; g.add(this.rim); this.turn = new THREE.Group(); this.rim.add(this.turn);
      add(new THREE.TorusGeometry(0.165, 0.0145, lite ? 6 : 10, lite ? 22 : 40), M.suede, this.turn); const sp = [0, 2.2, -2.2].map((a) => bx(0.030, 0.135, 0.005, 0, -0.085, 0, 0.002).rotateZ(a)); add(mergeGeometries([...sp, new THREE.CylinderGeometry(0.036, 0.040, 0.03, 16).rotateX(Math.PI / 2)]), M.steel, this.turn); add(bx(0.018, 0.012, 0.022, 0, 0.166, 0, 0.003), M.yellow, this.turn); add(new THREE.CylinderGeometry(0.018, 0.018, 0.22, 10).rotateX(Math.PI / 2).translate(0, 0, 0.12), M.dark, this.rim);
    } else {
      this.book = new THREE.Group(); this.book.position.set(0, 0.17, 0.27); this.book.rotation.x = 0.62; g.add(this.book); const c = document.createElement('canvas'); c.width = 256; c.height = 180; const q = c.getContext('2d'); q.fillStyle = '#efece2'; q.fillRect(0, 0, 256, 180); q.fillStyle = '#26303c'; q.font = '700 19px "Comic Sans MS", "Segoe Print", cursive'; ['L4 long 80 R3', '! crest 60 L5', 'water 50 R2 tight', 'R6 100 jump', 'L3 opens 40', 'into R4 + mud'].forEach((l, i) => { q.fillText(l, 14, 30 + i * 26); q.fillStyle = '#9fb4c8'; q.fillRect(8, 37 + i * 26, 240, 1); q.fillStyle = i === 1 ? '#b3261e' : '#26303c'; }); const t = new THREE.CanvasTexture(c); t.colorSpace = THREE.SRGBColorSpace; t.anisotropy = 4; const page = mark(new THREE.MeshStandardMaterial({ map: t, roughness: 0.9, side: THREE.DoubleSide }));
      add(new THREE.PlaneGeometry(0.21, 0.15).rotateX(-Math.PI / 2).rotateY(Math.PI), page, this.book).position.y = 0.006; add(bx(0.225, 0.008, 0.165, 0, 0, 0, 0.002), M.dark, this.book); this.page = new THREE.Group(); this.page.position.set(0, 0.008, 0.075); this.book.add(this.page); add(new THREE.PlaneGeometry(0.21, 0.15).rotateX(-Math.PI / 2).rotateY(Math.PI).translate(0, 0, -0.075), page, this.page); this.page.visible = false; this.flip = 9;
    } return o;
  }

  /** Looking out through the driver's eyes: the detailed cockpit takes the place of all this, except for the co-driver. */
  hide(on) { for (const o of this.fit) o.visible = !on; const d = this.people[0]; d.g.visible = d.seat.visible = !on; }

  /** Once a frame. ax: the lean the body already has (model.update). */
  update(car, dt, ax, night) {
    this.t += dt; const t = this.t, vl = car.vel.x * car.X.x + car.vel.y * car.X.y + car.vel.z * car.X.z, vy = car.vel.x * car.Y.x + car.vel.y * car.Y.y + car.vel.z * car.Y.z, h = Math.max(dt, 1e-3), L = this.last || (this.last = { x: vl, y: vy, z: car.vF });
    const cl = (v, k) => clamp(v, -k, k), acc = V(cl((vl - L.x) / h + car.w.y * car.vF, 45), cl((vy - L.y) / h, 60), cl((car.vF - L.z) / h, 60)); L.x = vl; L.y = vy; L.z = car.vF; if (dt < 5e-4) acc.set(0, 0, 0); this.dials.emissiveIntensity = lerp(0.5, 1.5, night);
    // Changing gear, pulling the handbrake
    if (car.shiftT > 0 && !this.was) this.hand = 0.42; this.was = car.shiftT > 0; this.hand = Math.max(0, (this.hand || 0) - dt); const pull = this.pull = lerp(this.pull || 0, car.input.hand > 0.3 ? 1 : 0, damp(16, dt)), sh = Math.sin(Math.PI * sat(this.hand / 0.42)); this.lever.rotation.x = 0.20 * Math.sin(Math.PI * 2 * sat(this.hand / 0.42)); this.brake.rotation.x = -0.12 - 0.42 * pull;
    const turn = -car.steerNow * 4.2; this.turn.rotation.z = turn;
    for (const o of this.people) {
      const { g, head, r, v } = o, n = Math.min(4, Math.ceil(dt / 0.008)), q = dt / n || 0; for (let i = 0; i < n && dt < 0.2; i++) { v.x += (-acc.x * 1.0 - r.x * 420 - v.x * 24) * q; v.y += (-acc.y * 0.8 - r.y * 520 - v.y * 26) * q; v.z += (-acc.z * 1.0 - r.z * 420 - v.z * 24) * q; r.addScaledVector(v, q); } r.x = cl(r.x, 0.075); r.y = cl(r.y, 0.035); r.z = cl(r.z, 0.10);
      g.rotation.z = ax.x * 0.40 + r.x * -0.7; g.rotation.x = r.z * 0.5; g.position.y = 0.62 + r.y * 0.35;
      head.position.set(r.x * 0.55, 0.60 + r.y * 0.5, -0.055 + r.z * 0.6); let yaw, pitch;
      if (o.s > 0) { yaw = Math.atan2(vl, Math.max(car.vF, 6)) * 0.75 + car.steerNow * 0.35; pitch = 0.03; }
      else { o.next -= dt; if (o.next < 0) { o.up = !o.up; o.next = o.up ? 0.5 + 0.8 * Math.abs(Math.sin(t * 7.1)) : 1.4 + 2.2 * Math.abs(Math.sin(t * 3.3)); if (!o.up && Math.sin(t * 5.7) > 0.2) this.flip = 0; } yaw = o.up ? 0.05 * Math.sin(t) : -0.04; pitch = o.up ? 0.02 : 0.52; }
      o.look = lerp(o.look, clamp(yaw, -0.85, 0.85), damp(7, dt)); o.down = lerp(o.down, pitch, damp(8, dt)); head.rotation.set(o.down + r.z * 3.2 - r.y * 2.2, o.look, -ax.x * 0.7 - r.x * 3.4, 'YXZ');
      if (o.s > 0) { for (const a of o.arms) this._wheelHand(a, turn, a.t < 0 ? Math.max(sh, pull) : 0, pull > sh); } else this._notes(o, dt, t);
    }
  }
  /** Hands move with the wheel for a quarter turn, then let it slide through. */
  _wheelHand(a, turn, away, brake) {
    const phi = Math.PI / 2 - a.t * 1.36 + clamp(turn, -1.2, 1.2) * 0.92, cs = Math.cos(phi), sn = Math.sin(phi), rot = this.rim.quaternion, P = V(cs * 0.165, sn * 0.165, 0).applyQuaternion(rot).add(this.rim.position), tan = V(-sn, cs, 0).applyQuaternion(rot).multiplyScalar(a.t), rad = V(-cs, -sn, 0).applyQuaternion(rot), fwd = V(0, 0, 1).applyQuaternion(rot);
    const Z = fwd.multiplyScalar(0.80).addScaledVector(rad, 0.42).addScaledVector(UP, 0.18); let Y = tan;
    if (away > 0.001) { const top = brake ? V(-0.02 - 0.33, 0.48 + 0.30 * Math.cos(this.brake.rotation.x) - 0.62, this.brake.position.z + 0.30 * Math.sin(this.brake.rotation.x) + 0.22) : V(0.03 - 0.33, 0.48 + this.levH - 0.62, this.lever.position.z + 0.22), k = away * away * (3 - 2 * away); P.lerp(top, k); Z.lerp(V(-0.55, -0.15, 0.75), k); Y.lerp(V(0.15, 1, 0.1), k); }
    this._hold(a, P, Y, Z, V(a.t * 0.75, -1, -0.15));
  }
  _hold(a, P, Y, Z, pole) { Y.normalize(); Z.addScaledVector(Y, -Z.dot(Y)).normalize(); const X = V().crossVectors(Y, Z); a.hand.quaternion.setFromRotationMatrix(_m.makeBasis(X, Y, Z)); a.hand.position.copy(P); a.T.copy(P).addScaledVector(Z, -0.125); reach(a.S, a.T, pole, a); }
  _notes(o, dt, t) {
    const b = this.book; b.position.set(o.r.x * 0.5, 0.17 + 0.02 * Math.sin(t * 1.3) + o.r.y, 0.27 + o.r.z * 0.4); this.flip += dt; const f = this.flip / 0.55, on = f < 1; this.page.visible = on; if (on) this.page.rotation.x = 2.9 * f * f * (3 - 2 * f);
    for (const a of o.arms) { const q = b.quaternion, P = V(a.t * 0.108, 0.004, a.t < 0 && on ? 0.07 - 0.12 * f : -0.015).applyQuaternion(q).add(b.position); if (a.t < 0 && on) P.y += 0.09 * Math.sin(Math.PI * f); this._hold(a, P, V(0, 0.1, 1).applyQuaternion(q), V(-a.t * 0.75, 0.25, 0.45).applyQuaternion(q), V(a.t * 0.9, -1, -0.3)); }
  }
}
