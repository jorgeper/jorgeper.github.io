// Trees, undergrowth and grass. Near trees are real meshes built from scanned fronds; beyond ~45 m each tree
// becomes a card that shows one of eight photographed sides and is lit through its own normal map.
import * as THREE from 'three';
import { U, MEADOW, NOISE, PLACE, placeU, patch, rep } from '../render/shared.js';
import { VEG_TILE, FAR_TILE, GRASS_TILE, SPECIES } from './gen.js';
import { fetchBytes, rng } from '../core/util.js';
import { BARK, GROWN, SHEET, TWIGS, growTrees, paintTwigs } from './trees.js';

const LAYERS = 21, SCANS = 20, TREES = 16, MID = 540, OPEN = 150;    // OPEN: how far things that stand alone in the desert stay whole
let NEAR = 44, LOWR = 58; // how far full plant models reach; beyond that, photo cards take over
export function setDetail(k) { NEAR = Math.round(44 * k); LOWR = Math.round(58 * k); }
const TREE_INFO = [ // half width, height, atlas top, atlas height, model scale, trunk radius
  [3.6, 18.9, 0, 768, 1, 0.26], [3.2, 14.1, 768, 768, 1, 0.24], [3.7, 14.5, 1536, 768, 1, 0.22],
  [2.75, 8.8, 2304, 384, 1, 0.09], [2.3, 7.8, 2688, 384, 1, 0.08], [2.3, 5.9, 3072, 384, 1, 0.07], [2.5, 4.6, 3456, 256, 2.1, 0.2],
  [0.72, 2.75, 3712, 256, 1.9, 0.24], [0.5, 0.56, 3968, 128, 1.7, 0], [0.62, 0.56, 3968, 128, 1.8, 0]];
const SOLID = { rock0: [0.55, 0.45], rock1: [0.75, 0.6], rock2: [0.9, 0.9], boulder: [1.2, 1.3], stump: [0.42, 0.38], log: [0.35, 0.35], red0: [1.0, 0.75], red1: [0.95, 1.0], red2: [0.55, 0.45], aloe: [0.22, 1.4] };
export const TINT = { fir: [0.60, 0.72, 0.60], sap: [0.95, 1.1, 0.85], leaf: [1.15, 1.15, 0.8], fern: [1.0, 1.05, 0.8], shrub: [0.72, 0.8, 0.62], rock: [0.95, 0.95, 0.95], quiver: [1.1, 1.1, 1.0], bush: [1.5, 1.45, 1.15], aloe: [1.1, 1.15, 1.0], red: [1.45, 1.12, 0.92], birch: [1.05, 1.08, 0.72], pine: [0.92, 0.98, 0.86], snag: [1, 1, 1], acacia: [1.15, 1.12, 0.85] };
const AUTUMN = /* glsl */`vec3 autumn(vec3 c, float t){ float l = dot(c,vec3(.3,.59,.11)); vec3 h = t < .34 ? mix(vec3(1.0,.66,.09),vec3(1.0,.50,.05),t*2.9) : t < .72 ? mix(vec3(1.0,.42,.045),vec3(.86,.22,.035),(t-.34)*2.6) : t < .9 ? vec3(.66,.085,.03) : vec3(.62,.60,.14); return h*l*3.1; }`;

async function image(url, w, h) {
  const b = await createImageBitmap(await (await fetch(url)).blob(), { colorSpaceConversion: 'none', premultiplyAlpha: 'none', imageOrientation: 'none' });
  const g = new OffscreenCanvas(w, h).getContext('2d', { willReadFrequently: true }); g.drawImage(b, 0, 0, w, h); return g.getImageData(0, 0, w, h).data;
}
/** Decode through WebGL-safe unpremultiplied paths; a canvas would lose colour under transparent texels. */
function flat(img, w, h, srgb, aniso) {
  const t = new THREE.Texture(img); t.flipY = false; t.premultiplyAlpha = false; t.colorSpace = srgb ? THREE.SRGBColorSpace : THREE.NoColorSpace;
  t.minFilter = THREE.LinearMipmapLinearFilter; t.anisotropy = aniso; t.needsUpdate = true; return t;
}
export async function loadPlants(aniso, onStep) {
  const S = 1024, N = 512, col = new Uint8Array(S * S * 4 * LAYERS), nrm = new Uint8Array(N * N * 4 * LAYERS);
  const bmp = async (u) => createImageBitmap(await (await fetch(u)).blob(), { colorSpaceConversion: 'none', premultiplyAlpha: 'none' });
  const jobs = Array.from({ length: SCANS }, async (_, i) => {
    const [c, n] = await Promise.all([image(`assets/veg/m${i}_c.webp`, S, S), image(`assets/veg/m${i}_n.webp`, N, N)]);
    if (i === 7) { const t = paintTwigs(c); bleed(t, S); col.set(t, TWIGS * S * S * 4); for (let k = TWIGS * N * N * 4; k < nrm.length; k += 4) { nrm[k] = nrm[k + 1] = 128; nrm[k + 2] = 170; nrm[k + 3] = 255; } } bleed(c, S); col.set(c, i * S * S * 4); nrm.set(n, i * N * N * 4); onStep && onStep();
  });
  const [bin, fc, fn] = await Promise.all([fetchBytes('assets/veg/plants.b64.txt'), bmp('assets/veg/far_c.webp'), bmp('assets/veg/far_n.webp'), ...jobs]);
  const arr = (d, s, srgb) => { const t = new THREE.DataArrayTexture(d, s, s, LAYERS); t.format = THREE.RGBAFormat; t.type = THREE.UnsignedByteType; t.colorSpace = srgb ? THREE.SRGBColorSpace : THREE.NoColorSpace; t.wrapS = t.wrapT = THREE.RepeatWrapping; t.magFilter = THREE.LinearFilter; t.minFilter = THREE.LinearMipmapLinearFilter; t.generateMipmaps = true; t.anisotropy = aniso; t.needsUpdate = true; return t; };
  onStep && onStep();
  const hl = new Uint32Array(bin, 0, 1)[0], head = JSON.parse(new TextDecoder().decode(new Uint8Array(bin, 4, hl))), o = 4 + hl, geo = {};
  for (const k in head) {
    const h = head[k], g = new THREE.InstancedBufferGeometry();
    g.setAttribute('position', new THREE.BufferAttribute(new Float32Array(bin, o + h.p, h.nv * 3), 3));
    g.setAttribute('normal', new THREE.BufferAttribute(new Int8Array(bin, o + h.n, h.nv * 4), 4, true));
    g.setAttribute('uv', new THREE.BufferAttribute(new Float32Array(bin, o + h.uv, h.nv * 2), 2));
    g.setAttribute('aMisc', new THREE.BufferAttribute(new Uint8Array(bin, o + h.m, h.nv * 4), 4));
    g.setIndex(new THREE.BufferAttribute(new Uint16Array(bin, o + h.i, h.ni), 1)); geo[k] = g;
  }
  return { geo, col: arr(col, S, true), nrm: arr(nrm, N, false), farC: flat(fc, 2048, 4096, true, 4), farN: flat(fn, 2048, 4096, false, 4) };
}
/** The trees that are grown, not scanned: they need the renderer to have their picture taken. */
export function plantMore(T, renderer) { growTrees(T, renderer); for (let i = 0; i < GROWN.length; i++) TREE_INFO[10 + i] = T.info[i]; return T; }
/** Spread leaf colour under the transparent texels so distant mips do not pick up black fringes. */
function bleed(d, S) {
  let r = 0, g = 0, b = 0, n = 0, clear = 0;
  for (let i = 0; i < d.length; i += 4) { if (d[i + 3] > 200) { r += d[i]; g += d[i + 1]; b += d[i + 2]; n++; } else if (d[i + 3] < 8) clear++; }
  if (clear < 1000) return;
  r /= n; g /= n; b /= n; for (let i = 0; i < d.length; i += 4) if (d[i + 3] < 24) { d[i] = r; d[i + 1] = g; d[i + 2] = b; }
}

const WIND = /* glsl */`
uniform float uTime; uniform vec2 uWind, uOrg; uniform vec3 uCarPos, uEye;
vec3 windAt(vec3 w, float flex, float ph){
  float g = sin(dot(w.xz+uOrg,vec2(.035,.028))+uTime*.9)*.5+.5, s = sin(uTime*1.7+w.x*.21+w.z*.17)+.5*sin(uTime*3.1+w.z*.4);
  vec3 d = vec3(uWind.x,0.,uWind.y)*(.35+.65*g)*(.55+.25*s)*flex*flex*.55;
  d += vec3(sin(uTime*5.3+ph*6.28),.6*sin(uTime*6.7+ph*11.),cos(uTime*4.9+ph*9.))*flex*.028*(.4+g); return d; }
vec3 shove(vec3 w, float h){ // plants lean out of the way of the car
  vec2 d = w.xz-uCarPos.xz; float l = length(d), k = smoothstep(2.4,.7,l)*smoothstep(2.4,.2,abs(w.y-uCarPos.y)); return vec3(d/max(l,.05)*k*h*.9,-k*h*.55).xzy; }
`;
const IGN = 'float dith(vec2 p){ return fract(52.9829189*fract(dot(p,vec2(.06711056,.00583715)))); }';

function nearMaterial(T, tint, low, k) {
  const m = new THREE.MeshStandardMaterial({ roughness: 1, metalness: 0, side: THREE.DoubleSide, alphaTest: 0.36, alphaToCoverage: true });
  m.defines = { ...m.defines, TRANSLUCENT: 'vKind*' + (low ? '1.0' : '.8') };
  const u = { tPC: { value: T.col }, tPN: { value: T.nrm }, uTint: { value: new THREE.Vector3(...tint) }, uTime: U.uTime, uWind: U.uWind, uOrg: U.uOrg, uCarPos: U.uCarPos, uEye: U.uEye, uRange: { value: new THREE.Vector2(k === 'red' || k === 'aloe' ? OPEN : low ? LOWR : NEAR, low ? 14 : 6) }, uWet: U.uWet, tPlace: U.tPlace, uPlace: U.uPlace, uSnow: U.uSnow };
  const vert = /* glsl */`
attribute vec4 aInst; attribute vec2 aInst2; attribute vec4 aMisc; uniform vec2 uRange; varying vec3 vPuv; varying float vKind, vAO, vFade, vTint; varying vec3 vLand; ${WIND} ${PLACE}
vec3 plant(vec3 p, out float fade){
  float c = cos(aInst2.x), s = sin(aInst2.x); p = vec3(p.x*c+p.z*s,p.y,-p.x*s+p.z*c)*aInst.w;
  vec3 b = (modelMatrix*vec4(aInst.xyz,1.)).xyz; { vec4 pl = placeAt(b.xz); vLand = vec3(snowAt(pl,aInst2.y),smoothstep(.2,.8,pl.y+(aInst2.y-.5)*.5),pl.w); } p = mat3(modelMatrix)*p; float d = distance(b.xz,uEye.xz); fade = clamp((uRange.x-d)/uRange.y+.5,0.,1.);
  vec3 w = b+p; float fl = aMisc.y/255.; w += windAt(w,fl,aMisc.w/255.+aInst2.y); ${low ? 'w += shove(w,fl*.8*aInst.w);' : ''} return w; }
`;
  patch(m, 'plant' + (low ? 'L' : 'H') + (/leaf|fern|shrub|birch|pine|snag|acacia/.test(k) ? k : ''), (sh) => {
    Object.assign(sh.uniforms, u); placeU(sh);
    sh.vertexShader = vert + sh.vertexShader;
    sh.vertexShader = rep(sh.vertexShader, '#include <beginnormal_vertex>', `float cI=cos(aInst2.x), sI=sin(aInst2.x); vec3 objectNormal = vec3(normal.x*cI+normal.z*sI,normal.y,-normal.x*sI+normal.z*cI);`);
    sh.vertexShader = rep(sh.vertexShader, '#include <begin_vertex>', `vec3 transformed = plant(position,vFade); vPuv = vec3(uv,floor(aMisc.x+.5)); vKind = aMisc.z; vAO = attributeAO(); vTint = aInst2.y;`).replace('void main() {', 'attribute vec4 normalAO; void main() {').replace('attribute vec4 normalAO; ', '').replace('vAO = attributeAO();', 'vAO = aAO;');
    sh.vertexShader = 'attribute float aAO;\n' + sh.vertexShader;
    sh.vertexShader = rep(sh.vertexShader, '#include <project_vertex>', 'vec4 mvPosition = viewMatrix*vec4(transformed,1.); gl_Position = projectionMatrix*mvPosition;');
    sh.vertexShader = rep(sh.vertexShader, '#include <worldpos_vertex>', 'vec4 worldPosition = vec4(transformed,1.);');
    sh.fragmentShader = `uniform sampler2DArray tPC, tPN; uniform vec3 uTint; uniform float uWet; varying vec3 vPuv, vLand; varying float vKind, vAO, vFade, vTint; ${AUTUMN} ${/birch|pine|snag|acacia/.test(k) ? BARK : ''}\n` + sh.fragmentShader;
    sh.fragmentShader = rep(sh.fragmentShader, '#include <map_fragment>', /* glsl */`
      vec4 pc = texture(tPC,vPuv); vec4 pn = texture(tPN,vPuv);
      vec2 tx = fwidth(vPuv.xy)*1024.; float lod = max(0.,.5*log2(max(dot(tx,tx),1e-6)));
      diffuseColor.a = vKind > .5 ? min(1.,pc.a*(1.+lod*.32)) : 1.;
      diffuseColor.rgb = pc.rgb*mix(vec3(1.),uTint*mix(vec3(.82,.88,.8),vec3(1.2,1.1,.98),vTint),vKind)*mix(1.,.72,uWet*(1.-vKind));
      ${/birch|pine|snag|acacia/.test(k) ? `if(vKind < .5) diffuseColor.rgb = bark(pc.rgb,vPuv.xy,${k === 'birch' ? '1.' : k === 'pine' ? '2.' : '3.'})*mix(1.,.72,uWet);` : ''} ${k === 'birch' ? 'if(vLand.y > .01 && vKind > .5) diffuseColor.rgb = mix(diffuseColor.rgb, autumn(pc.rgb,.02+.34*fract(vTint*7.3)), vLand.y);' : ''}
      ${k === 'leaf' ? 'if(vLand.y > .01) diffuseColor.rgb = mix(diffuseColor.rgb, vKind > .5 ? autumn(pc.rgb,fract(vTint*7.3)) : mix(pc.rgb,vec3(dot(pc.rgb,vec3(.33)))*vec3(2.6,2.55,2.4)*mix(1.,.25,step(.72,fract(vPuv.y*23.+vPuv.x*3.))*step(.5,fract(vPuv.x*5.))),.75), vLand.y);' : k === 'fern' || k === 'shrub' ? 'if(vLand.y > .01) diffuseColor.rgb = mix(diffuseColor.rgb, dot(pc.rgb,vec3(.3,.59,.11))*mix(vec3(2.3,1.25,.42),vec3(1.6,.62,.22),vTint), vLand.y*.85);' : ''}`);
    sh.fragmentShader = rep(sh.fragmentShader, '#include <alphatest_fragment>', '#include <alphatest_fragment>\n diffuseColor.a *= vFade; if(diffuseColor.a < .06) discard;');
    sh.fragmentShader = rep(sh.fragmentShader, '#include <roughnessmap_fragment>', 'float roughnessFactor = mix(clamp(pn.b*1.05,.35,1.),.68,vKind); roughnessFactor *= mix(1.,.6,uWet);');
    sh.fragmentShader = rep(sh.fragmentShader, '#include <normal_fragment_begin>', 'float faceDirection = gl_FrontFacing ? 1. : -1.; vec3 normal = normalize(vNormal)*(vKind > .5 ? 1. : faceDirection); vec3 nonPerturbedNormal = normal;');
    sh.fragmentShader = rep(sh.fragmentShader, '#include <normal_fragment_maps>', /* glsl */`
      { vec3 q0 = dFdx(-vViewPosition), q1 = dFdy(-vViewPosition); vec2 s0 = dFdx(vPuv.xy), s1 = dFdy(vPuv.xy);
        vec3 q1p = cross(q1,normal), q0p = cross(normal,q0); vec3 T = q1p*s0.x+q0p*s1.x, B = q1p*s0.y+q0p*s1.y; float dt = max(dot(T,T),dot(B,B));
        float sc = dt == 0. ? 0. : inversesqrt(dt); vec2 k = (pn.xy*2.-1.)*mix(1.,.5,vKind); normal = normalize(T*(k.x*sc)-B*(k.y*sc)+normal); }
      if(vLand.x > .01){ float up = dot(normalize(vNormal),(viewMatrix*vec4(0.,1.,0.,0.)).xyz); up = mix(up,abs(up),step(.5,vKind)); ${/birch|pine|leaf|acacia|fern|shrub|sap|bush/.test(k) ? `if(${/fern|shrub|bush|sap/.test(k) ? 'true' : 'vKind > .5'}){ up = max(up, .50+.22*sin(vTint*40.)); diffuseColor.rgb = mix(diffuseColor.rgb, vec3(dot(diffuseColor.rgb,vec3(.3,.59,.11)))*vec3(1.15,1.0,.80), vLand.x*.7); }` : ''} // hoar frost: leaves are never bright green in the snow
        float sn = vLand.x*smoothstep(mix(.35,.26,vKind),mix(.75,.78,vKind), up + (pn.z-.5)*.25 + (vTint-.5)*.2)*mix(1.,.86,vKind); diffuseColor.rgb = mix(diffuseColor.rgb, vec3(.82,.85,.90), sn); }`);
    sh.fragmentShader = rep(sh.fragmentShader, '#include <aomap_fragment>', 'reflectedLight.indirectDiffuse *= vAO*vAO; reflectedLight.indirectSpecular *= vAO*vAO*.6; reflectedLight.directDiffuse *= mix(.55,1.,vAO);');
  });
  const depth = new THREE.ShaderMaterial({ uniforms: u, side: THREE.DoubleSide,
    vertexShader: vert + 'void main(){ vPuv = vec3(uv,floor(aMisc.x+.5)); vKind = aMisc.z; vec3 w = plant(position,vFade); gl_Position = projectionMatrix*viewMatrix*vec4(w,1.); }',
    fragmentShader: 'uniform sampler2DArray tPC; varying vec3 vPuv; varying float vKind, vFade; void main(){ if(vFade < .5 || (vKind > .5 && texture(tPC,vPuv).a < .3)) discard; gl_FragColor = vec4(1.); }' });
  return { m, depth };
}

function farMaterial(T) {
  const m = new THREE.MeshStandardMaterial({ roughness: 0.9, metalness: 0, side: THREE.DoubleSide, alphaTest: 0.34, alphaToCoverage: true });
  m.defines = { ...m.defines, TRANSLUCENT: 'vFol*.55*nn.b' };
  const ff = [0.40, 0.46, 0.44], fs = [0.85, 0.95, 0.80], tint = [ff, ff, ff, fs, fs, fs, [0.95, 0.95, 0.7], [1.05, 1.05, 0.95], [1.35, 1.3, 1.05], [1.35, 1.3, 1.05], ...['birch', 'birch', 'pine', 'pine', 'snag', 'acacia'].map((k) => TINT[k].map((v) => v * 0.74))]; // the full scans are lighter than the frond sprites
  const u = { tFC: { value: T.farC }, tFN: { value: T.farN }, tFC2: { value: T.farC2 }, tFN2: { value: T.farN2 }, uTime: U.uTime, uWind: U.uWind, uOrg: U.uOrg, uCarPos: U.uCarPos, uEye: U.uEye, uSunDir: U.uSunDir, tPlace: U.tPlace, uPlace: U.uPlace, uSnow: U.uSnow,
    uSp: { value: TREE_INFO.map((t, i) => new THREE.Vector4(t[0] * t[4], t[1] * t[4], t[2] / (i < 10 ? 4096 : SHEET[1]), t[3] / (i < 10 ? 4096 : SHEET[1]))) }, uTi: { value: tint.map((t) => new THREE.Vector3(...t)) } };
  const vert = /* glsl */`
attribute vec4 aInst; attribute vec3 aInst2; uniform vec3 uSunDir; uniform vec2 uRange; uniform vec4 uSp[16]; uniform vec3 uTi[16]; varying vec2 vU0, vU1, vLand; varying float vSheet, vAt, vMix, vFade, vTint, vX, vH; varying vec3 vR, vF, vTi; ${WIND} ${PLACE}
vec3 card(vec2 q, bool light, vec2 range){
  vSheet = step(9.5,aInst2.z); float bi = vSheet*step(aInst2.z,11.5); vAt = mix(fract(aInst2.y*7.3),.02+.34*fract(aInst2.y*7.3),bi); vec4 sp = uSp[int(aInst2.z+.5)]; vTi = uTi[int(aInst2.z+.5)]; vec3 b = (modelMatrix*vec4(aInst.xyz,1.)).xyz; { vec4 pl = placeAt(b.xz); vLand = vec2(snowAt(pl,aInst2.y),smoothstep(.2,.8,pl.y+(aInst2.y-.5)*.5)*max(bi,step(5.5,aInst2.z)*step(aInst2.z,6.5))); }
  vec3 F = light ? vec3(viewMatrix[0][2],0.,viewMatrix[2][2]) : vec3(uEye.x-b.x,0.,uEye.z-b.z); F = normalize(F); vec3 R = vec3(F.z,0.,-F.x);
  vF = F; vR = R; vX = q.x*2.; vH = q.y; vTint = aInst2.y;
  float a = (atan(F.x,F.z)-aInst2.x)/.785398163, f = floor(a); vMix = a-f; float i0 = mod(f,8.), i1 = mod(f+1.,8.);
  float v = sp.z+sp.w*(1.-clamp(q.y,.002,.998)); vU0 = vec2((i0+.5+q.x*.985)/8.,v); vU1 = vec2((i1+.5+q.x*.985)/8.,v);
  float d = distance(b.xz,uEye.xz), jit = fract(aInst2.x*7.31)*30.; vFade = clamp((d-range.x)/6.+.5,0.,1.); if(d > range.y+jit || d < range.x-4.) vFade = -1.;
  vec3 w = b+(R*q.x*2.*sp.x+vec3(0.,q.y*(sp.y+.1)-.1,0.))*aInst.w; w += windAt(w,pow(q.y,1.6)*.62,aInst2.y)*step(d,200.); return vFade < 0. ? vec3(0.,-9e4,0.) : w; }
`;
  const make = (range) => {
    const uu = { ...u, uRange: { value: new THREE.Vector2(...range) } }, mm = m.clone(); mm.defines = m.defines;
    patch(mm, 'treecard', (sh) => {
      Object.assign(sh.uniforms, uu); placeU(sh); sh.vertexShader = vert + sh.vertexShader;
      sh.vertexShader = rep(sh.vertexShader, '#include <beginnormal_vertex>', 'vec3 objectNormal = vec3(0.,1.,0.);');
      sh.vertexShader = rep(sh.vertexShader, '#include <begin_vertex>', 'vec3 transformed = card(position.xy,false,uRange);');
      sh.vertexShader = rep(sh.vertexShader, '#include <project_vertex>', 'vec4 mvPosition = viewMatrix*vec4(transformed,1.); gl_Position = projectionMatrix*mvPosition;');
      // Look the shadow up nearer the sun-side surface of the crown rather than on the flat card.
      sh.vertexShader = rep(sh.vertexShader, '#include <worldpos_vertex>', 'vec4 worldPosition = vec4(transformed+uSunDir*uSp[int(aInst2.z+.5)].x*.62*aInst.w+vF*.4,1.);');
      sh.fragmentShader = `uniform sampler2D tFC, tFN, tFC2, tFN2; varying vec2 vU0, vU1, vLand; varying float vSheet, vAt, vMix, vFade, vTint, vX, vH; varying vec3 vR, vF, vTi; float vFol; ${IGN} ${AUTUMN}\n` + sh.fragmentShader;
      sh.fragmentShader = rep(sh.fragmentShader, '#include <map_fragment>', /* glsl */`
        vec4 c0, c1; vec3 nn0, nn1; if(vSheet > .5){ c0 = texture2D(tFC2,vU0); c1 = texture2D(tFC2,vU1); nn0 = texture2D(tFN2,vU0).rgb; nn1 = texture2D(tFN2,vU1).rgb; } else { c0 = texture2D(tFC,vU0); c1 = texture2D(tFC,vU1); nn0 = texture2D(tFN,vU0).rgb; nn1 = texture2D(tFN,vU1).rgb; } float k = smoothstep(.3,.7,vMix); float wa = c0.a*(1.-k), wb = c1.a*k; vec4 pc = vec4((c0.rgb*wa+c1.rgb*wb)/max(wa+wb,.001), wa+wb);
        vec3 nn = mix(nn0,nn1,k);
        vec2 tx = fwidth(vU0)*vec2(2048.,4096.); float lod = max(0.,.5*log2(max(min(tx.x*tx.x,tx.y*tx.y),1e-6)));
        diffuseColor.a = min(1.,pc.a*(1.+lod*.34)); vFol = smoothstep(.0,.08,pc.g-pc.r*.92);
        diffuseColor.rgb = pc.rgb*mix(vec3(1.),vTi*mix(vec3(.82,.88,.8),vec3(1.2,1.1,.98),vTint),vFol); if(vLand.y > .01) diffuseColor.rgb = mix(diffuseColor.rgb, mix(pc.rgb*mix(1.9,1.,vSheet),autumn(pc.rgb,vAt)*.85,vFol), vLand.y);`);
      sh.fragmentShader = rep(sh.fragmentShader, '#include <alphatest_fragment>', '#include <alphatest_fragment>\n diffuseColor.a *= vFade; if(diffuseColor.a < .06) discard;');
      sh.fragmentShader = rep(sh.fragmentShader, '#include <normal_fragment_begin>', /* glsl */`vec3 lN = vec3(nn.xy*2.-1.,0.); lN.z = sqrt(max(0.,1.-dot(lN.xy,lN.xy)));
        vec3 wN = normalize(vR*(lN.x*.6+vX*.75)+vec3(0.,1.,0.)*(lN.y*.6+.38)+vF*(lN.z*.5+.25)); vec3 normal = normalize((viewMatrix*vec4(wN,0.)).xyz); vec3 nonPerturbedNormal = normal;
        if(vLand.x > .01){ float sn = vLand.x*smoothstep(.16,.74, lN.y*.9 + (nn.b-.5)*.9 + (vTint-.5)*.25)*mix(.35,.88,vFol); float gr = smoothstep(.02,.10,diffuseColor.g-max(diffuseColor.r,diffuseColor.b))*vLand.x; diffuseColor.rgb = mix(diffuseColor.rgb, vec3(dot(diffuseColor.rgb,vec3(.3,.59,.11)))*vec3(1.15,1.0,.80), gr*.8); diffuseColor.rgb = mix(diffuseColor.rgb, vec3(.80,.83,.88), max(sn,gr*.5)); }`);
      sh.fragmentShader = rep(sh.fragmentShader, '#include <normal_fragment_maps>', '');
      sh.fragmentShader = rep(sh.fragmentShader, '#include <aomap_fragment>', 'float cao = .25+.75*nn.b; cao *= mix(.6,1.,smoothstep(0.,.5,vH)); reflectedLight.indirectDiffuse *= cao; reflectedLight.indirectSpecular *= cao*.5; reflectedLight.directDiffuse *= mix(.5,1.,nn.b);');
    });
    const depth = new THREE.ShaderMaterial({ uniforms: uu, side: THREE.DoubleSide, vertexShader: vert + 'void main(){ vec3 w = card(position.xy,true,uRange); gl_Position = projectionMatrix*viewMatrix*vec4(w,1.); }',
      fragmentShader: 'uniform sampler2D tFC, tFC2; varying vec2 vU0; varying float vFade, vSheet; void main(){ if(vFade < .5 || (vSheet > .5 ? texture2D(tFC2,vU0).a : texture2D(tFC,vU0).a) < .3) discard; gl_FragColor = vec4(1.); }' });
    return { m: mm, depth };
  };
  return { mid: make([NEAR, MID]), far: make([MID, 1e5]) };
}

function grassMaterial() {
  const m = new THREE.MeshStandardMaterial({ roughness: 0.75, metalness: 0, side: THREE.DoubleSide }); m.defines = { ...m.defines, TRANSLUCENT: '.9*vT' };
  const u = { uTime: U.uTime, uWind: U.uWind, uOrg: U.uOrg, uCarPos: U.uCarPos, uEye: U.uEye, uGrassR: { value: 62 } };
  patch(m, 'grass', (sh) => {
    Object.assign(sh.uniforms, u); placeU(sh);
    sh.vertexShader = `attribute vec4 aInst; attribute vec2 aInst2; attribute vec4 aBlade; uniform float uGrassR; varying float vT; varying vec3 vC, vHead; ${WIND} ${NOISE} ${MEADOW} ${PLACE}\n` + sh.vertexShader;
    sh.vertexShader = rep(sh.vertexShader, '#include <beginnormal_vertex>', 'vec3 objectNormal = vec3(0.,1.,0.);');
    sh.vertexShader = rep(sh.vertexShader, '#include <begin_vertex>', /* glsl */`
      vec3 b = (modelMatrix*vec4(aInst.xyz,1.)).xyz; float d = distance(b.xz,uEye.xz), t = aBlade.w; float fade = smoothstep(uGrassR,uGrassR*.72,d);
      vec4 pl = placeAt(b.xz), md = meadow(b.xz+uOrg)*(1.-pl.w); float sno = snowAt(pl,aInst2.y), hd = step(9.5,aBlade.z), fr = fract(aInst2.y*31.7), fw = step(fr,(.05+.50*md.w)*(1.-.7*pl.y)*(1.-.8*pl.w))*step(sno,.25); float c = cos(aInst2.x), s = sin(aInst2.x), H = aInst.w*.44*fade*(1.-.35*pl.w-.25*pl.z), dry = step(.62-.5*pl.y-pl.w,aInst2.y), k = fract(aInst2.y*7.77+aBlade.z*3.1);
      H *= mix(1.,1.45,dry*step(.45,k))*mix(1.,.62,sno)*(1.+.35*md.y-.12*md.x); bool head = hd*fw > .5; if(head) t = 1.; vec2 side = vec2(position.z,-position.x); 
      vec3 p = vec3(aBlade.x,0.,aBlade.y)*(.6+.5*aInst.w); float lean = position.y*(.35+.5*k)*mix(1.,.6,dry); 
      p += vec3(position.x,0.,position.z)*lean*t*t*H*1.6 + vec3(0.,t*(1.-.22*t*lean)*H*(.6+.6*k),0.);
      p.xz += side*aBlade.z*.0; float wd = head ? 0. : (.0085+.0008*d)*(1.-t*.86)*mix(1.,.62,dry); p.xz += normalize(side)*wd*sign(normal.x); if(!head && hd > .5) p.xz = -p.xz;
      p = vec3(p.x*c+p.z*s,p.y,-p.x*s+p.z*c); vec3 transformed = b+p; float fl = t*H*1.7; transformed += windAt(transformed,fl,k)+shove(transformed,t*H); vHead = vec3(0.);
      if(head){ float a5 = aBlade.w < .25 ? 3.77-1.257*step(0.,normal.x) : aBlade.w < .75 ? 5.03-3.77*step(0.,normal.x) : 0.; vec2 o = vec2(sin(a5),cos(a5)); float sz = (.020+.0011*d)*(.75+.6*fract(k*9.1))*fade; vec3 up = normalize(vec3(position.x*.5,1.,position.z*.5)+normalize(uEye-b)*.9), ax = normalize(cross(up,vec3(0.,0.,1.))), ay = cross(ax,up); transformed += (ax*o.x+ay*o.y)*sz; vHead = vec3(o,1.); }
      vT = t; float n = vnoise((b.xz+uOrg)*.16); vec3 gr = mix(vec3(.105,.15,.03),vec3(.20,.215,.055),k*.6+n*.5), st = mix(vec3(.38,.29,.13),vec3(.30,.25,.11),k); st = mix(st, mix(vec3(.46,.26,.08),vec3(.34,.20,.07),k), pl.y*.7); st = mix(st, vec3(.52,.40,.21), pl.w); gr = mix(gr, vec3(.30,.255,.10), md.x*.75); gr = mix(gr, vec3(.062,.135,.020)*(.8+.5*k), md.y*.75);
      vC = mix(gr,st,clamp(dry*.85+(n-.55)*.5*t,0.,1.)); vC = mix(vC*vec3(.62,.6,.55),vC*1.15,t); vC = mix(vC, mix(vec3(.70,.76,.85),mix(st*1.3,vec3(.74,.80,.88),step(.5,k)),smoothstep(.25,.8,t)), sno); { float hz = md.z*(1.-pl.y*.4)*step(.25,fract(fr*5.3)); vC = mix(vC, mix(vec3(.070,.060,.032),vec3(.36,.125,.255)*(.65+.7*k),smoothstep(.35,.9,t)), hz*(1.-sno)*.9); } // heather
      if(head){ float q = fract(vnoise((b.xz+uOrg)*.05+300.)*3.+fr*.35); vC = pl.w > .5 ? vec3(.85,.32,.05) : q < .28 ? vec3(.80,.79,.72) : q < .52 ? vec3(.86,.60,.035) : q < .72 ? vec3(.34,.20,.66) : q < .88 ? vec3(.72,.24,.44) : vec3(.74,.045,.025); }
      if(fade <= .01) transformed.y = -9e4;`);
    sh.vertexShader = rep(sh.vertexShader, '#include <project_vertex>', 'vec4 mvPosition = viewMatrix*vec4(transformed,1.); gl_Position = projectionMatrix*mvPosition;');
    sh.vertexShader = rep(sh.vertexShader, '#include <worldpos_vertex>', 'vec4 worldPosition = vec4(transformed+vec3(0.,.05,0.),1.);');
    sh.fragmentShader = 'varying float vT; varying vec3 vC, vHead;\n' + sh.fragmentShader;
    sh.fragmentShader = rep(sh.fragmentShader, '#include <map_fragment>', 'diffuseColor.rgb = vHead.z > .5 ? mix(vec3(.62,.40,.04),vC*(.72+.4*length(vHead.xy)),smoothstep(.20,.34,length(vHead.xy))) : vC;');
    sh.fragmentShader = rep(sh.fragmentShader, '#include <normal_fragment_begin>', 'vec3 normal = normalize(vNormal); vec3 nonPerturbedNormal = normal;');
    sh.fragmentShader = rep(sh.fragmentShader, '#include <aomap_fragment>', 'float ga = .3+.7*vT; reflectedLight.indirectDiffuse *= ga; reflectedLight.indirectSpecular *= ga*.4; reflectedLight.directDiffuse *= .5+.5*vT;');
  });
  return m;
}
function tuft() {
  const r = rng(5), pos = [], nor = [], bl = [], idx = [], had = [];
  for (let b = 0; b < 11; b++) {
    let a = r() * 6.283, q = Math.sqrt(r()) * 0.17, la = a + (r() - 0.5) * 1.6, hh = 0.4 + r() * 0.9, id = r(); if (b > 7) { [a, q, la, hh, id] = had[b - 3]; id += 10; } had.push([a, q, la, hh, id]); const lx = Math.sin(la), lz = Math.cos(la), k = pos.length / 3; // the last three can be the flowers of the three before
    for (const [t, s] of [[0, -1], [0, 1], [0.5, -1], [0.5, 1], [1, 1]]) { pos.push(lx, hh, lz); nor.push(s, 0, 0); bl.push(Math.sin(a) * q, Math.cos(a) * q, id, t); }
    idx.push(k, k + 1, k + 2, k + 1, k + 3, k + 2, k + 2, k + 3, k + 4);
  }
  return { pos: new THREE.Float32BufferAttribute(pos, 3), nor: new THREE.Float32BufferAttribute(nor, 3), bl: new THREE.Float32BufferAttribute(bl, 4), idx: new THREE.Uint16BufferAttribute(idx, 1) };
}

export class Vegetation {
  constructor(root, jobs, T, q = {}) {
    this.root = root; this.jobs = jobs; this.q = { grass: 1, grassR: 62, ...q };
    this.tiles = new Map(); this.far = new Map(); this.grass = new Map(); this.tick = 0; this.nx = 1e9; this.nz = 1e9;
    const f = farMaterial(T); this.fm = f; this.gm = grassMaterial(); this.tuft = tuft();
    const quad = new THREE.PlaneGeometry(1, 1); quad.translate(0, 0.5, 0); this.quad = quad;
    this.near = {}; this.group = new THREE.Group(); root.add(this.group);
    const mats = {}; const matFor = (s) => { const k = s.replace(/\d/, ''), low = !(k in { fir: 1, sap: 1, leaf: 1, quiver: 1, bush: 1, birch: 1, pine: 1, snag: 1, acacia: 1 }); return mats[k] || (mats[k] = nearMaterial(T, TINT[k] || TINT.rock, low, k)); };
    for (const s of SPECIES) {
      const src = T.geo[s], g = new THREE.InstancedBufferGeometry(), cap = (NEAR > 50 ? 2 : 1) * (s.startsWith('fern') ? 2600 : s.startsWith('shrub') ? 900 : s.startsWith('red') ? 700 : 260), n = src.attributes.normal;
      g.setAttribute('position', src.attributes.position); g.setAttribute('normal', n); g.setAttribute('uv', src.attributes.uv); g.setAttribute('aMisc', src.attributes.aMisc); g.setIndex(src.index);
      const ao = new Uint8Array(n.count); for (let i = 0; i < n.count; i++) ao[i] = Math.max(0, n.array[i * 4 + 3]) * 2; g.setAttribute('aAO', new THREE.BufferAttribute(ao, 1, true));
      const a = new THREE.InstancedBufferAttribute(new Float32Array(cap * 4), 4), b = new THREE.InstancedBufferAttribute(new Float32Array(cap * 2), 2); a.setUsage(THREE.DynamicDrawUsage); b.setUsage(THREE.DynamicDrawUsage);
      g.setAttribute('aInst', a); g.setAttribute('aInst2', b); g.instanceCount = 0;
      const { m, depth } = matFor(s), mesh = new THREE.Mesh(g, m); mesh.customDepthMaterial = depth; mesh.castShadow = mesh.receiveShadow = true; mesh.frustumCulled = false; this.group.add(mesh); if (SPECIES.indexOf(s) >= TREES) mesh.layers.set(1);
      // Each view draws only the plants it can see: they are kept in the order [shade the car, in front of the camera, the rest].
      const N = { A: new Float32Array(cap * 4), B: new Float32Array(cap * 2), k: new Uint8Array(cap), shade: 0, seen: 0, rad: SPECIES.indexOf(s) < TREES ? 8 : 2.5, tall: SPECIES.indexOf(s) < TREES ? TREE_INFO[SPECIES.indexOf(s)][1] * TREE_INFO[SPECIES.indexOf(s)][4] * 1.3 : 3 };
      mesh.onBeforeRender = (r, sc, cam) => { g.instanceCount = cam.userData.all ? N.n : N.seen; };
      mesh.onBeforeShadow = (r, o, cam, sh) => { g.instanceCount = sh === this.cam0 ? N.shade : sh === this.cam1 ? N.n : N.seen; };
      this.near[s] = Object.assign(N, { mesh, a, b, cap, n: 0, R: /red|aloe/.test(s) ? OPEN + 8 : SPECIES.indexOf(s) < TREES ? NEAR + 5 : LOWR + 10 });
    }
  }
  _cards(d, mat, x, z, size, shadow) {
    if (!d.length) return null;
    const n = d.length / 7, a = new Float32Array(n * 4), b = new Float32Array(n * 3); let lo = 1e9, hi = -1e9;
    for (let i = 0; i < n; i++) { for (let k = 0; k < 4; k++) a[i * 4 + k] = d[i * 7 + k]; for (let k = 0; k < 3; k++) b[i * 3 + k] = d[i * 7 + 4 + k]; lo = Math.min(lo, d[i * 7 + 1]); hi = Math.max(hi, d[i * 7 + 1]); }
    const g = new THREE.InstancedBufferGeometry(); g.setAttribute('position', this.quad.attributes.position); g.setAttribute('normal', this.quad.attributes.normal); g.setAttribute('uv', this.quad.attributes.uv); g.setIndex(this.quad.index);
    g.setAttribute('aInst', new THREE.InstancedBufferAttribute(a, 4)); g.setAttribute('aInst2', new THREE.InstancedBufferAttribute(b, 3)); g.instanceCount = n;
    g.boundingSphere = new THREE.Sphere(new THREE.Vector3(size / 2, (lo + hi) / 2 + 10, size / 2), Math.hypot(size * 0.72, (hi - lo) / 2 + 14));
    const m = new THREE.Mesh(g, mat.m); m.customDepthMaterial = mat.depth; m.castShadow = shadow; m.receiveShadow = shadow; m.position.set(x, 0, z); m.matrixAutoUpdate = false; m.updateMatrix(); this.root.add(m); return m;
  }
  _sweep(map, cx, cz, size, R, want) {
    const x0 = Math.floor((cx - R) / size), x1 = Math.floor((cx + R) / size), z0 = Math.floor((cz - R) / size), z1 = Math.floor((cz + R) / size); let ok = true;
    for (let j = z0; j <= z1; j++) for (let i = x0; i <= x1; i++) {
      const d = Math.hypot(Math.max(i * size - cx, 0, cx - (i + 1) * size), Math.max(j * size - cz, 0, cz - (j + 1) * size)); if (d > R) continue;
      const k = i + ':' + j; let t = map.get(k); if (!t) { t = { i, j, ready: false }; map.set(k, t); want(t, d); } t.d = d; t.used = this.tick; if (!t.ready) ok = false;
    }
    for (const [k, t] of map) if (t.used !== this.tick && Math.hypot((t.i + 0.5) * size - cx, (t.j + 0.5) * size - cz) > R + size * 1.6) { t.dead = true; if (t.mesh) { this.root.remove(t.mesh); t.mesh.geometry.dispose(); } map.delete(k); }
    return ok;
  }
  update(cx, cz) {
    this.tick++; const T = VEG_TILE;
    if (this.tick % 6 === 1) {
      const a = this._sweep(this.tiles, cx, cz, T, MID + 40, (t, d) => this.jobs.run('vegetation', [t.i, t.j], d / 30 + 1).then((r) => {
        if (t.dead) return; t.data = r; t.ready = true; let n = 0; for (let s = 0; s < TREES; s++) n += (r[SPECIES[s]] || []).length / 6;
        t.first = []; const f = new Float32Array(n * 7); let k = 0; for (let s = 0; s < TREES; s++) { t.first[s] = k / 7; const q = r[SPECIES[s]]; if (q) for (let i = 0; i < q.length; i += 6) { for (let e = 0; e < 6; e++) f[k + e] = q[i + e]; f[k + 6] = s; k += 7; } }
        t.mesh = this._cards(f, this.fm.mid, t.i * T, t.j * T, T, true); this.dirty = true;
      }));
      const b = this._sweep(this.far, cx, cz, FAR_TILE, 2300, (t, d) => this.jobs.run('farForest', [t.i, t.j], d / 60 + 8).then((r) => { if (t.dead) return; t.ready = true; t.mesh = this._cards(r, this.fm.far, t.i * FAR_TILE, t.j * FAR_TILE, FAR_TILE, false); }));
      this.complete = a && b;
    }
    if (this.q.grass > 0 && this.tick % 3 === 0) {
      const R = this.q.grassR, G = GRASS_TILE;
      this._sweep(this.grass, cx, cz, G, R, (t, d) => this.jobs.run('grass', [t.i, t.j, G, Math.round(1300 * this.q.grass)], d / 12).then((r) => {
        if (t.dead) return; t.ready = true; const n = r.length / 6; if (!n) return; const a = new Float32Array(n * 4), b = new Float32Array(n * 2); let lo = 1e9, hi = -1e9;
        for (let i = 0; i < n; i++) { for (let k = 0; k < 4; k++) a[i * 4 + k] = r[i * 6 + k]; b[i * 2] = r[i * 6 + 4]; b[i * 2 + 1] = r[i * 6 + 5]; lo = Math.min(lo, a[i * 4 + 1]); hi = Math.max(hi, a[i * 4 + 1]); }
        const g = new THREE.InstancedBufferGeometry(), u = this.tuft; g.setAttribute('position', u.pos); g.setAttribute('normal', u.nor); g.setAttribute('aBlade', u.bl); g.setIndex(u.idx);
        g.setAttribute('aInst', new THREE.InstancedBufferAttribute(a, 4)); g.setAttribute('aInst2', new THREE.InstancedBufferAttribute(b, 2)); g.boundingSphere = new THREE.Sphere(new THREE.Vector3(G / 2, (lo + hi) / 2, G / 2), Math.hypot(G * 0.75, (hi - lo) / 2 + 1));
        const m = new THREE.Mesh(g, this.gm); m.layers.set(1); m.receiveShadow = true; m.position.set(t.i * G, 0, t.j * G); m.matrixAutoUpdate = false; m.updateMatrix(); this.root.add(m); t.mesh = m; t.n = n;
      }));
      for (const t of this.grass.values()) if (t.mesh) { const f = 1 - 0.78 * Math.min(1, Math.max(0, (t.d - 10) / (R - 14))); t.mesh.geometry.instanceCount = Math.max(1, Math.floor(t.n * f)); }
    }
    if (this.dirty || Math.hypot(cx - this.nx, cz - this.nz) > 1.5) this._fill(cx, cz);
  }
  clear() {
    for (const map of [this.tiles, this.far, this.grass]) { for (const t of map.values()) { t.dead = true; if (t.mesh) { this.root.remove(t.mesh); t.mesh.geometry.dispose(); } } map.clear(); }
    this.complete = false; this.dirty = true;
  }
  /** Everything within R metres has been planted. */
  nearReady(cx, cz, R) { let n = 0; for (const t of this.tiles.values()) { if (Math.hypot(Math.max(t.i * VEG_TILE - cx, 0, cx - (t.i + 1) * VEG_TILE), Math.max(t.j * VEG_TILE - cz, 0, cz - (t.j + 1) * VEG_TILE)) > R) continue; if (!t.ready) return false; n++; } return n > 4; }
  /** Gather everything close enough to deserve a real mesh. */
  _fill(cx, cz) {
    this.dirty = false; this.nx = cx; this.nz = cz; const T = VEG_TILE, ox = Math.round(cx / 64) * 64, oz = Math.round(cz / 64) * 64; this.group.position.set(ox, 0, oz); this.group.updateMatrixWorld();
    for (const k in this.near) this.near[k].n = 0;
    for (const t of this.tiles.values()) { if (!t.data || Math.hypot(Math.max(t.i * T - cx, 0, cx - (t.i + 1) * T), Math.max(t.j * T - cz, 0, cz - (t.j + 1) * T)) > OPEN + 10) continue;
      for (const k in t.data) { const N = this.near[k], q = t.data[k], R = N.R, dx = t.i * T, dz = t.j * T, A = N.A, B = N.B;
        for (let i = 0; i < q.length && N.n < N.cap; i += 6) { const x = q[i] + dx, z = q[i + 2] + dz; if ((x - cx) ** 2 + (z - cz) ** 2 > R * R || !q[i + 3]) continue; const n = N.n++; A[n * 4] = x - ox; A[n * 4 + 1] = q[i + 1]; A[n * 4 + 2] = z - oz; A[n * 4 + 3] = q[i + 3]; B[n * 2] = q[i + 4]; B[n * 2 + 1] = q[i + 5]; } } }
  }
  /** Sort the near plants for this frame. car: render-relative; ox, oz: origin; sun: towards the light. */
  arrange(camera, car, sun, ox, oz, shadows) {
    this.cam0 = shadows.lights[0].shadow.camera; this.cam1 = shadows.lights[1].shadow.camera;
    const gx = this.group.position.x - ox, gz = this.group.position.z - oz, e = camera.matrixWorld.elements, px = e[12] - gx, pz = e[14] - gz; let fx = -e[8], fz = -e[10], l = Math.hypot(fx, fz); const down = l < 0.5; fx /= l || 1; fz /= l || 1;
    const pe = camera.projectionMatrix.elements, th = 1 / pe[0] * (1 + Math.abs(e[9]) * 0.9 / Math.max(l, 0.2)) + 0.04, sec = Math.sqrt(1 + th * th), h = Math.hypot(sun.x, sun.z), sx = -sun.x / (h || 1), sz = -sun.z / (h || 1), run = Math.min(h / Math.max(sun.y, 0.06), 12), cx = car.x - gx, cz = car.z - gz;
    for (const k in this.near) { const N = this.near[k], A = N.A, B = N.B, a = N.a.array, b = N.b.array, K = N.k, R = N.rad; let n0 = 0, n1 = 0;
      for (let i = 0; i < N.n; i++) { const x = A[i * 4], z = A[i * 4 + 2]; let dx = cx - x, dz = cz - z; const t = Math.max(0, Math.min(N.tall * A[i * 4 + 3] * run, dx * sx + dz * sz)); dx -= sx * t; dz -= sz * t; if (dx * dx + dz * dz < (24 + R) * (24 + R)) { K[i] = 0; n0++; continue; }
        dx = x - px; dz = z - pz; const d = dx * fx + dz * fz, s = Math.abs(dx * fz - dz * fx); if (down || (d > -R && s < Math.max(d, 0) * th + R * sec)) { K[i] = 1; n1++; } else K[i] = 2; }
      const at = [0, n0, n0 + n1]; for (let i = 0; i < N.n; i++) { const j = at[K[i]]++; a[j * 4] = A[i * 4]; a[j * 4 + 1] = A[i * 4 + 1]; a[j * 4 + 2] = A[i * 4 + 2]; a[j * 4 + 3] = A[i * 4 + 3]; b[j * 2] = B[i * 2]; b[j * 2 + 1] = B[i * 2 + 1]; }
      N.shade = n0; N.seen = n0 + n1; N.mesh.visible = N.n > 0; if (!N.n) continue; N.a.clearUpdateRanges(); N.a.addUpdateRange(0, N.n * 4); N.b.clearUpdateRanges(); N.b.addUpdateRange(0, N.n * 2); N.a.needsUpdate = N.b.needsUpdate = true; }
  }
  /** Solid things around a point: {x, z, y, r, h, kind, sp}. */
  solids(x, z, R, out = []) {
    out.length = 0; const T = VEG_TILE;
    for (let j = Math.floor((z - R) / T); j <= Math.floor((z + R) / T); j++) for (let i = Math.floor((x - R) / T); i <= Math.floor((x + R) / T); i++) {
      const t = this.tiles.get(i + ':' + j); if (!t || !t.data) continue;
      for (const k in t.data) { const si = SPECIES.indexOf(k), so = SOLID[k]; if ((si >= TREES && !so) || si === 8 || si === 9) continue; const q = t.data[k];
        for (let e = 0; e < q.length; e += 6) { const px = q[e] + i * T, pz = q[e + 2] + j * T; if (Math.abs(px - x) > R || Math.abs(pz - z) > R) continue; const s = q[e + 3]; if (!s) continue;
          out.push({ x: px, z: pz, y: q[e + 1], r: (so ? so[0] : TREE_INFO[si][5]) * s, h: so ? so[1] * s : TREE_INFO[si][1] * TREE_INFO[si][4] * s, kind: so ? (k === 'stump' || k === 'log' ? 'wood' : k === 'aloe' ? 'sapling' : 'rock') : si >= 3 && si < 6 ? 'sapling' : 'tree', sp: k, sc: s, rot: q[e + 4], tint: q[e + 5], tile: t, i: e, card: si < TREES ? (t.first[si] + e / 6) : undefined }); } }
    }
    return out;
  }
}
