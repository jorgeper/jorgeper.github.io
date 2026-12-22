// Everything that flies: dust, stones, mud, water, flames, glass. Particles are launched once and then
// follow a closed-form path in the vertex shader, so thousands cost almost nothing on the CPU.
import * as THREE from 'three';
import { U, FOG, LAMPS } from '../render/shared.js';
import { noise2, rng, smoothstep } from '../core/util.js';

export const KIND = { DUST: 0, WATER: 1, MIST: 2, STONE: 3, MUD: 4, FLAME: 5, SPARK: 6, LEAF: 7, GLASS: 8, SMOKE: 9, STEAM: 10 };
const CAP = 15000;

/** 4x4 sheet: r = coverage, g/b = surface direction, a = fine detail. */
function atlas() {
  const C = 192, N = C * 4, d = new Uint8Array(N * N * 4), r = rng(11);
  const fb = (x, y) => { let s = 0, a = 0.5; for (let i = 0; i < 5; i++) { s += a * noise2(x, y); x = x * 2.03 + 9.7; y = y * 2.03 + 3.1; a *= 0.5; } return s; };
  const cell = (i, f) => {
    const ox = (i % 4) * C, oy = ((i / 4) | 0) * C, h = new Float32Array(C * C), aa = new Float32Array(C * C);
    for (let y = 0; y < C; y++) for (let x = 0; x < C; x++) { const u = (x + 0.5) / C * 2 - 1, v = (y + 0.5) / C * 2 - 1, q = f(u, v); h[y * C + x] = q[0]; aa[y * C + x] = q[1] ?? 0.5; }
    for (let y = 0; y < C; y++) for (let x = 0; x < C; x++) {
      const k = y * C + x, g = (a, b) => h[Math.min(C - 1, Math.max(0, b)) * C + Math.min(C - 1, Math.max(0, a))];
      const nx = (g(x - 2, y) - g(x + 2, y)) * 4, ny = (g(x, y - 2) - g(x, y + 2)) * 4, l = Math.hypot(nx, ny, 1), o = ((oy + y) * N + ox + x) * 4;
      d[o] = Math.min(1, Math.max(0, h[k])) * 255; d[o + 1] = (nx / l * 0.5 + 0.5) * 255; d[o + 2] = (ny / l * 0.5 + 0.5) * 255; d[o + 3] = Math.min(1, Math.max(0, aa[k])) * 255;
    }
  };
  for (let i = 0; i < 4; i++) { const s = i * 17.3 + 2; cell(i, (u, v) => { const R = Math.hypot(u, v), w = fb(u * 1.6 + s, v * 1.6 - s), e = 1 - R + w * 0.75; return [smoothstep(0.02, 0.85, e) * smoothstep(1, 0.72, R), 0.5 + 0.8 * fb(u * 4 + s, v * 4)]; }); }
  // Water: 4-5 ragged sheets breaking into drops, 6 loose drops, 7 one streak
  for (let i = 4; i < 7; i++) {
    const n = i === 6 ? 26 : 60, P = Array.from({ length: n }, () => { const a = r() * 6.283, q = Math.sqrt(r()) * 0.86; return [Math.cos(a) * q, Math.sin(a) * q, 0.012 + 0.05 * r() ** 3 * (i === 6 ? 1.5 : 1)]; }), s = i * 7.7;
    cell(i, (u, v) => { let h = 0; for (const p of P) { const e = 1 - Math.hypot(u - p[0], (v - p[1]) * 0.8) / p[2]; if (e > h) h = e; } h = Math.sqrt(h); if (i < 6) { const R = Math.hypot(u, v), w = 1 - Math.abs(fb(u * 2.6 + s, v * 2.6)) * 3.6, web = smoothstep(0.35, 0.95, w + (0.45 - R) * 0.7) * smoothstep(0.95, 0.35, R); h = Math.max(h, web * 0.85); } return [h * smoothstep(1, 0.9, Math.max(Math.abs(u), Math.abs(v))), h]; });
  }
  cell(7, (u, v) => { const e = Math.max(0, 1 - Math.abs(u) / (0.32 * Math.sqrt(Math.max(0, 1 - v * v)) + 1e-3)); return [Math.sqrt(e), 0.5]; });
  for (let i = 8; i < 12; i++) { const s = i * 5.1, a = 0.62 + r() * 0.25; cell(i, (u, v) => { const t = Math.atan2(v, u), R = Math.hypot(u, v * (1 + (i % 2) * 0.35)), e = a + 0.24 * noise2(Math.cos(t) * 1.1 + s, Math.sin(t) * 1.1) + 0.07 * noise2(u * 5 + s, v * 5) - R; return [smoothstep(0, 0.12, e) * (0.4 + 0.6 * Math.sqrt(Math.min(1, Math.max(0, e) * 1.6))), 0.55 + 0.7 * fb(u * 3 + s, v * 3)]; }); }
  cell(12, (u, v) => { const R = Math.hypot(u * 1.25, v), w = fb(u * 2.5 + 3, v * 2.5); return [smoothstep(0, 0.9, 1 - R + w * 0.6), smoothstep(0.3, 1.1, 1.15 - R)]; });
  cell(13, (u, v) => [Math.exp(-(u * u * 22 + v * v * 1.8)) * smoothstep(1, 0.7, Math.abs(v)), 1]);
  cell(14, (u, v) => { const w = 0.42 * Math.sqrt(Math.max(0, 1 - v * v)) * (1 - v * 0.35); return [Math.abs(u) < w ? 1 : 0, 0.5 + 0.4 * Math.exp(-(u * u) * 300)]; });
  cell(15, (u, v) => [u + v * 0.4 < 0.55 && v - u * 0.7 < 0.6 && v > -0.75 && u > -0.7 + v * 0.3 ? 0.8 : 0, 0.8]);
  const t = new THREE.DataTexture(d, N, N); t.minFilter = THREE.LinearMipmapLinearFilter; t.magFilter = THREE.LinearFilter; t.generateMipmaps = true; t.needsUpdate = true; return t;
}

export class Particles {
  constructor(pipe) {
    this.scene = new THREE.Scene(); this.head = 0; this.lo = CAP; this.hi = -1; this.count = 0; this.now = 0;
    const g = new THREE.InstancedBufferGeometry(), q = new THREE.PlaneGeometry(2, 2); g.setAttribute('position', q.attributes.position); g.setIndex(q.index);
    const at = (n, s) => { const a = new THREE.InstancedBufferAttribute(new Float32Array(CAP * s), s); a.setUsage(THREE.DynamicDrawUsage); g.setAttribute(n, a); return a; };
    this.A = at('aP', 4); this.B = at('aV', 4); this.C = at('aS', 4); this.D = at('aC', 4); this.E = at('aK', 4); // pos+birth, vel+life, size0 size1 drag gravity, colour+alpha, kind seed ground stretch
    g.instanceCount = CAP; for (let i = 0; i < CAP; i++) this.A.array[i * 4 + 3] = -1e3;
    this.u = { tAtlas: { value: atlas() }, uNow: { value: 0 }, uSunColor: U.uSunColor, uAmbient: U.uAmbient, uCarPos: U.uCarPos, uWind: U.uWind, tS1: { value: null }, uSM1: { value: new THREE.Matrix4() }, uEyeY: { value: 0 }, uRes: U.uResolution, uCarV: { value: new THREE.Vector3() }, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: U.uTailC, ...pipe.camU, ...pipe.fogU };
    const m = new THREE.ShaderMaterial({ uniforms: this.u, transparent: true, depthTest: false, depthWrite: false, blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneMinusSrcAlphaFactor, side: THREE.DoubleSide,
      vertexShader: /* glsl */`
attribute vec4 aP, aV, aS, aC, aK; uniform float uNow, uEyeY; uniform vec3 uCarPos; uniform vec2 uWind; uniform highp sampler2DShadow tS1; uniform mat4 uSM1; 
varying vec2 vUv; varying vec4 vC; varying float vK, vT, vZ, vSh; varying vec3 vR, vUp, vW, vLamp; varying vec4 vFog; ${FOG} ${LAMPS}
void main(){
  float age = uNow-aP.w, t = age/aV.w; vT = t; vK = aK.x;
  if(t < 0. || t >= 1.){ gl_Position = vec4(2.,2.,2.,1.); return; }
  float k = max(aS.z,.01), e = (1.-exp(-k*age))/k; vec3 p = aP.xyz+aV.xyz*e; p.y -= aS.w*(age-e)/k; vec3 vel = aV.xyz*exp(-k*age); vel.y -= aS.w*(1.-exp(-k*age))/k;
  bool soft = vK < .5 || abs(vK-2.) < .5 || vK > 8.5; 
  if(soft){ float dr = smoothstep(.1,1.,t); p.xz += uWind*age*.55*dr; p += vec3(sin(aK.y*40.+age*1.3),.4*sin(aK.y*70.+age),cos(aK.y*60.+age*1.1))*.22*min(age,1.5); }
  float s = mix(aS.x,aS.y,soft ? 1.-exp(-t*2.6) : t);
  if(!soft && p.y < aK.z){ float d = aK.z-p.y; p.y = aK.z+abs(d)*.22*step(d,.8); vel.y = 0.; } 
  if(soft) p.y = max(p.y, aK.z+s*.18);
  vec4 v = viewMatrix*vec4(p,1.); vZ = -v.z; vec2 q = position.xy; float a = aK.y*6.283+(soft ? (aK.y-.5)*age*1.1 : (aK.y-.5)*age*26.*step(aK.w,.01));
  vec3 vv = (viewMatrix*vec4(vel,0.)).xyz; vec2 dir = vec2(cos(a),sin(a)); float st = 1.;
  if(aK.w > 0.){ float l = length(vv.xy); if(l > .3) dir = vec2(vv.y,-vv.x)/l; st = 1.+l*aK.w; }
  vec2 o = q.x*dir*s + q.y*vec2(-dir.y,dir.x)*s*st; v.xy += o; gl_Position = projectionMatrix*v; vR = vec3(dir,st);
  vec3 cam = cameraPosition; vW = p-cam;
  float cell = vK < .5 || vK > 8.5 ? floor(aK.y*3.99) : vK < 1.5 ? (aK.w > .05 && aS.x < .06 ? 7. : 4.+floor(aK.y*2.99)) : vK < 2.5 ? floor(aK.y*3.99) : vK < 4.5 ? 8.+floor(aK.y*3.99) : vK < 5.5 ? 12. : vK < 6.5 ? 13. : vK < 7.5 ? 14. : 15.;
  vUv = (vec2(mod(cell,4.),floor(cell/4.))+q*.485+.5)/4.;
  // Sunlight reaching the particle, from the same shadow map as everything else.
  vec4 c = uSM1*vec4(p,1.); vec3 sc = c.xyz/c.w; vSh = max(abs(sc.x-.5),abs(sc.y-.5)) < .49 ? texture(tS1,vec3(sc.xy,sc.z-.0006)) : .8;
  // However big the splash, the car itself stays in sight: thin out what passes between it and the camera.
  vec3 ax = uCarPos+vec3(0.,.4,0.)-cam; float L = length(ax); ax /= L; float al = dot(p-cam,ax), dl = length(p-cam-ax*al), clr = smoothstep(L+1.2,L-.6,al);
  vC = aC; if(soft){ vC.a *= smoothstep(0.,.06,t)*pow(1.-t,1.35);
    vC.a *= mix(1.,mix(.12,1.,smoothstep(.5,3.0,dl)),clr); vC.a *= smoothstep(.5,2.6,vZ-s*.3); }
  else vC.a *= (vK > 4.5 && vK < 6.5) ? 1.-t : smoothstep(1.,.8,t)*smoothstep(.25,.8,vZ)*(vK < 1.5 ? mix(1.,mix(.16,1.,smoothstep(.4,2.6,dl)),clr)*mix(1.,smoothstep(.6,3.2,vZ),step(.05,s)) : 1.);
  vLamp = lampsAt(p); vec3 dirW = normalize(p-cam); vFog = atmosphere(dirW,length(p-cam),uEyeY);
}`,
      fragmentShader: /* glsl */`
uniform sampler2D tAtlas, tDepth; uniform vec2 uNF, uRes; uniform vec3 uSunColor, uAmbient, uSunDir; varying vec2 vUv; varying vec4 vC; varying float vK, vT, vZ, vSh; varying vec3 vR, vUp, vW, vLamp; varying vec4 vFog;
void main(){
  vec4 s = texture2D(tAtlas,vUv); vec2 uv = gl_FragCoord.xy/uRes; float d = texture2D(tDepth,uv).r, z = uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x));
  bool soft = vK < .5 || abs(vK-2.) < .5 || vK > 8.5; float gap = z-vZ; float a = s.r*vC.a*(soft ? clamp(gap/.75,0.,1.) : step(0.,gap)); if(a < .004) discard;
  vec2 n2 = s.gb*2.-1.; n2 = vR.xy*n2.x+vec2(-vR.y,vR.x)*n2.y; vec3 nV = normalize(vec3(n2,soft ? .8 : .7)); vec3 L = normalize((viewMatrix*vec4(uSunDir,0.)).xyz);
  vec3 V = normalize(vW); float fw = max(dot(V,uSunDir),0.), nl = dot(nV,L); vec3 c;
  if(vK < .5 || vK > 8.5){ // lit volume: wraps round, glows when the sun is behind it
    float w = clamp(nl*.5+.5,0.,1.); float self = mix(1.,.72,s.r); c = vC.rgb*(uSunColor*vSh*(w*.30+.10)*self*(1.+1.9*pow(fw,5.)) + uAmbient*(.62+.28*nV.y)); }
  else if(vK < 1.5){ // water: mostly the light it bends and throws back
    float edge = pow(1.-nV.z,1.5), gl = pow(max(dot(normalize(L+vec3(0.,0.,1.)),nV),0.),42.); c = vC.rgb*(uAmbient*(.55+.5*nV.y)+uSunColor*vSh*(.10+.20*max(nl,0.)+.55*pow(fw,4.))) + uSunColor*vSh*gl*1.5 + uAmbient*edge*.35; a *= .55+.45*s.a; }
  else if(vK < 2.5) c = vC.rgb*(uAmbient*.95+uSunColor*vSh*(.16+.2*max(nl,0.)+.7*pow(fw,4.)));
  else if(vK < 4.5){ float g = vK > 3.5 ? pow(max(dot(normalize(L+vec3(0.,0.,1.)),nV),0.),24.)*.35 : 0.; c = vC.rgb*(.55+.8*s.a)*(uSunColor*vSh*max(nl,0.)*.32+uAmbient*(.7+.3*nV.y)) + uSunColor*vSh*g; a = smoothstep(.15,.5,s.r)*vC.a; }
  else if(vK < 5.5){ float h = s.a*(1.-vT*.7); c = mix(vec3(1.,.16,.02),mix(vec3(1.,.55,.12),vec3(.65,.75,1.),smoothstep(.75,1.,h)),smoothstep(.2,.7,h))*(3.+22.*h*h)*a; gl_FragColor = vec4(c,a*.1); return; }
  else if(vK < 6.5){ c = vec3(1.,.55,.2)*16.*a*(1.-vT); gl_FragColor = vec4(c,0.); return; }
  else if(vK < 7.5){ c = vC.rgb*(uSunColor*vSh*(abs(nl)*.3+.1)+uAmbient); }
  else { c = uAmbient*.6+uSunColor*vSh*pow(abs(nl),12.)*2.5; a *= .55; }
  c += vLamp*(vK > .5 && vK < 1.5 ? vC.rgb*.26+.10*pow(1.-nV.z,1.5) : vK > 7.5 && vK < 8.5 ? vec3(.5) : vC.rgb*.20);
  c = mix(vFog.rgb,c,vFog.a); gl_FragColor = vec4(c*a,a);
}` });
    const mesh = new THREE.Mesh(g, m); mesh.frustumCulled = false; mesh.layers.enableAll(); this.scene.add(mesh); this.mesh = mesh; this.g = g;
  }
  /** o: {x,y,z (render space), vx,vy,vz, life, s0, s1, drag, grav, r,g,b,a, kind, ground, stretch} */
  emit(x, y, z, vx, vy, vz, life, s0, s1, drag, grav, col, a, kind, ground = -1e4, stretch = 0) {
    const i = this.head, k = i * 4; this.head = (i + 1) % CAP; this.lo = Math.min(this.lo, i); this.hi = Math.max(this.hi, i); this.count++;
    const A = this.A.array, B = this.B.array, C = this.C.array, D = this.D.array, E = this.E.array;
    A[k] = x; A[k + 1] = y; A[k + 2] = z; A[k + 3] = this.now - Math.random() * 0.012; B[k] = vx; B[k + 1] = vy; B[k + 2] = vz; B[k + 3] = life; C[k] = s0; C[k + 1] = s1; C[k + 2] = drag; C[k + 3] = grav;
    D[k] = col[0]; D[k + 1] = col[1]; D[k + 2] = col[2]; D[k + 3] = a; E[k] = kind; E[k + 1] = Math.random(); E[k + 2] = ground; E[k + 3] = stretch;
  }
  clear() { this.A.array.fill(-1e3); this.lo = 0; this.hi = CAP - 1; }
  update(dt, camera, shadows) {
    this.now += dt; this.u.uNow.value = this.now; this.u.uEyeY.value = camera.matrixWorld.elements[13] + U.uOrigin.value.y;
    const l = shadows.lights[1].shadow; this.u.tS1.value = l.map ? l.map.depthTexture : null; this.u.uSM1.value.copy(l.matrix); this.mesh.visible = !!l.map;
    if (this.hi >= this.lo) for (const a of [this.A, this.B, this.C, this.D, this.E]) { a.clearUpdateRanges(); a.addUpdateRange(this.lo * 4, (this.hi - this.lo + 1) * 4); a.needsUpdate = true; }
    this.lo = CAP; this.hi = -1;
  }
}
