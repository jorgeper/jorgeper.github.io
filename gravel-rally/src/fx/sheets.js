// Water thrown up by a tyre leaves as a continuous sheet. It stretches as it flies, thins, tears into
// holes and strings, and only then turns to drops. Each wheel lays rows of points that fly on their own
// arcs; the surface between them is the sheet. Thick mud and ploughed snow use the same ribbons.
import * as THREE from 'three';
import { U, FOG, LAMPS, NOISE } from '../render/shared.js';
import { clamp, noise1 } from '../core/util.js';

const ROWS = 96, COLS = 9, EMIT = 8, N = ROWS * COLS * EMIT;
export class Sheets {
  constructor(pipe, scene) {
    const g = this.g = new THREE.BufferGeometry(), at = (n, s) => { const a = new THREE.BufferAttribute(new Float32Array(N * s), s); a.setUsage(THREE.DynamicDrawUsage); g.setAttribute(n, a); return a; };
    this.P = at('position', 3); this.V = at('aV', 4); this.S = at('aS', 4); this.C = at('aC', 4); this.idx = new THREE.BufferAttribute(new Uint16Array(ROWS * (COLS - 1) * EMIT * 6), 1); this.idx.setUsage(THREE.DynamicDrawUsage); g.setIndex(this.idx);
    this.e = Array.from({ length: EMIT }, () => ({ head: 0, birth: new Float32Array(ROWS).fill(-9), life: new Float32Array(ROWS), join: new Uint8Array(ROWS), on: false, u: 0, x: 0, y: 0, z: 0 })); this.now = 0; this.live = 0;
    this.u = { uNow: { value: 0 }, uSunColor: U.uSunColor, uAmbient: U.uAmbient, uCarPos: U.uCarPos, uEyeY: { value: 0 }, uRes: U.uResolution, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: U.uTailC, tS1: { value: null }, uSM1: { value: new THREE.Matrix4() }, ...pipe.camU, ...pipe.fogU };
    const m = new THREE.ShaderMaterial({ uniforms: this.u, transparent: true, depthTest: false, depthWrite: false, side: THREE.DoubleSide, blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneMinusSrcAlphaFactor,
      vertexShader: /* glsl */`attribute vec4 aV, aS, aC; uniform float uNow, uEyeY; uniform vec3 uCarPos; uniform highp sampler2DShadow tS1; uniform mat4 uSM1; varying vec4 vS, vC, vFog; varying vec3 vW, vLamp; varying float vT, vZ, vSh, vClr; ${FOG} ${LAMPS}
void main(){ // aV: velocity, birth.  aS: along, across, life, kind
  float age = max(uNow-aV.w,0.), k = .9, e = (1.-exp(-k*age))/k; vT = age/aS.z; vec3 p = position+aV.xyz*e; p.y -= 9.8*(age-e)/k; vS = aS; vC = aC; vec4 v = viewMatrix*vec4(p,1.); vZ = -v.z; vW = p; gl_Position = projectionMatrix*v;
  vec4 c = uSM1*vec4(p,1.); vec3 sc = c.xyz/c.w; vSh = max(abs(sc.x-.5),abs(sc.y-.5)) < .49 ? texture(tS1,vec3(sc.xy,sc.z-.0006)) : .8; vLamp = lampsAt(p);
  vec3 cam = cameraPosition, ax = uCarPos+vec3(0.,.4,0.)-cam; float L = length(ax); ax /= L; float al = dot(p-cam,ax), dl = length(p-cam-ax*al); vClr = mix(1.,mix(.22,1.,smoothstep(.3,2.2,dl)),smoothstep(L+1.,L-.8,al))*smoothstep(.5,2.4,vZ);
  vFog = atmosphere(normalize(p-cam),length(p-cam),uEyeY); }`,
      fragmentShader: /* glsl */`uniform sampler2D tDepth; uniform vec2 uNF, uRes; uniform vec3 uSunColor, uAmbient, uSunDir, uFogColor; varying vec4 vS, vC, vFog; varying vec3 vW, vLamp; varying float vT, vZ, vSh, vClr; ${NOISE}
void main(){
  float d = texture2D(tDepth,gl_FragCoord.xy/uRes).r, z = uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x)); if(z < vZ || vT >= 1.) discard;
  float kind = vS.w, v = vS.y; vec2 q = vec2(vS.x*2.6, v*4.2)*(kind > .5 && kind < 1.5 ? 1.9 : 1.), w = vec2(vnoise(q*1.3+3.),vnoise(q*1.3+11.))-.5; q += w*1.5; const mat2 R1 = mat2(.80,.60,-.60,.80), R2 = mat2(.28,.96,-.96,.28);
  float a = vnoise(R1*q*1.7), b = vnoise(R2*q*4.1+7.), s = 1.-abs(vnoise(R2*R1*q*2.3+19.)*2.-1.), n = a*.5+b*.2+s*.38;           // strings survive longest
  float rim = smoothstep(.62,1.,v)*.42+smoothstep(.10,.0,v)*.15, t = pow(vT,.62), thr = mix(-.10,1.02,t)+rim*(.35+.65*t);
  if(kind < .5){ // clear water: strings drawn out the way it flies, and an edge that is all fingers
    float f1 = 1.-abs(vnoise(vec2(vS.x*2.1+w.x*.5,v*.9))*2.-1.), f2 = 1.-abs(vnoise(vec2(vS.x*6.7+w.x,v*1.6+5.))*2.-1.), f3 = vnoise(vec2(vS.x*19.,v*2.6)); float bead = vnoise(vec2(vS.x*11.+w.y,v*17.+vS.x*3.)); n = f1*.40+f2*.34+f3*.26+(bead-.5)*(.10+.55*vT); thr = mix(.16,.98,pow(vT,.7))+smoothstep(.25,.95,v)*(.62-.25*f1); }
  if(kind > .5 && kind < 1.5) thr = mix(thr,1.02,.42)+.03; bool sand = kind > 2.5; float h = sand ? smoothstep(thr-.30,thr+.42,n) : smoothstep(thr-.05,thr+.10,n); if(h < .01) discard; float edge = 1.-smoothstep(thr+.04,thr+.26,n);           // torn edges bead up thick
  vec2 g = vec2(vnoise(R2*(q+vec2(.036,0.))*4.1+7.)-b, vnoise(R2*(q+vec2(0.,.036))*4.1+7.)-b)*5.;
  vec3 X = dFdx(vW), Y = dFdy(vW), N = normalize(cross(X,Y)), V = normalize(vW-cameraPosition); if(dot(N,V) > 0.) N = -N; N = normalize(N + (normalize(X)*g.x+normalize(Y)*g.y)*.75);
  float fr = .03+.97*pow(1.-clamp(-dot(N,V),0.,1.),4.), fw = max(dot(V,uSunDir),0.), nl = dot(N,uSunDir); vec3 H = normalize(uSunDir-V); float sp = pow(max(dot(N,H),0.),kind > .5 ? 40. : 160.);
  vec3 sky = uAmbient*(.7+.6*max(N.y,0.))+uFogColor*.25, c; float al;
  if(kind < .5){ float th = clamp(.16+.62*edge+.10*(1.-vT)+.30*smoothstep(.55,.95,n),0.,1.); al = h*(th*(.45+.55*vC.a)+fr*.4)*smoothstep(-.02,.17,v+.10*(n-.5))*(1.-.75*vT*vT); c = vC.rgb*(uAmbient*(1.45+.4*N.y)+uSunColor*vSh*(.09+.15*abs(nl)+.75*pow(fw,5.))+vLamp*.30) + sky*fr*.8 + uSunColor*vSh*sp*2.2 + vLamp*(fr*.25+.05*edge); }
  else if(kind < 1.5){ al = h*mix(.72,.98,edge); c = vC.rgb*(uAmbient*(.72+.2*N.y)+uSunColor*vSh*(.08+.12*max(nl,0.))+vLamp*.24) + (sky*fr*.10 + uSunColor*vSh*sp*.16 + vLamp*fr*.05); }
  else if(sand){ // grains, not a skin: no folds, no shine, and it thins to nothing instead of tearing
    float g1 = vnoise(q*31.), g2 = vnoise(q*67.+5.), st = vnoise(vec2(q.x*9.,q.y*1.3)); al = h*h*mix(.30,1.,smoothstep(.25,.8,g1*.5+g2*.5))*(.45+.55*st)*pow(1.-vT,1.3)*.62*smoothstep(1.,.7,v); c = vC.rgb*(uAmbient*1.0+uSunColor*vSh*(.17+.30*pow(fw,3.))+vLamp*.26)*(.86+.28*g2); }
  else { float gr = vnoise(q*14.); al = h*(.55+.4*gr)*(1.-vT*.5); c = vC.rgb*(uAmbient*(.9+.2*N.y)+uSunColor*vSh*(.12+.22*max(nl,0.)+.35*pow(fw,4.))+vLamp*.28)*(.85+.3*gr); }
  al = clamp(al,0.,1.)*vClr*smoothstep(0.,.05,vT+.02)*smoothstep(1.,.62,vT)*vC.a; c = mix(vFog.rgb,c,vFog.a); gl_FragColor = vec4(c*al,al); }` });
    this.mesh = new THREE.Mesh(g, m); this.mesh.frustumCulled = false; this.mesh.layers.enableAll(); this.mesh.visible = false; this.mesh.renderOrder = -1; scene.add(this.mesh); this.dirty = false;
  }
  clear() { for (const e of this.e) { e.birth.fill(-9); e.on = false; } }
  stop(i) { this.e[i].on = false; }

  /** Lay the sheet leaving emitter i up to where the wheel is now. (sx, sz) points outwards, (fx, fz) forwards. */
  lay(i, dt, x, y, z, sx, sz, fx, fz, speed, k, tall, col, kind) {
    const e = this.e[i], join = e.on && Math.hypot(x - e.x, z - e.z) < 3, n = join ? Math.max(1, Math.min(4, Math.ceil(dt * 130))) : 1, v = Math.min(speed, 34);
    for (let q = 1; q <= n; q++) {
      const f = q / n, bx = join ? e.x + (x - e.x) * f : x, by = join ? e.y + (y - e.y) * f : y, bz = join ? e.z + (z - e.z) * f : z, born = this.now - dt * (1 - f), h = e.head = (e.head + 1) % ROWS, base = (i * ROWS + h) * COLS, life = (kind >= 2 ? 0.62 : kind === 1 ? 0.72 : 0.40) * (0.6 + 0.45 * k) * Math.sqrt(tall);
      e.u += join ? Math.hypot(x - e.x, z - e.z) / n : 1; e.birth[h] = born; e.life[h] = life; e.join[h] = join || q > 1 ? 1 : 0; const T = this.now * 7 + i * 31;
      for (let c = 0; c < COLS; c++) {
        const r = c / (COLS - 1), wob = kind ? 1 + 0.30 * noise1(T + r * 1.7 + f * dt * 7) + (0.16 + 0.24 * r) * noise1(T * 2.7 + r * 4.3) : 1 + 0.22 * noise1(e.u * 0.55 + r * 1.2 + i * 31) + 0.34 * r * noise1(e.u * 1.7 + r * 0.8 + i * 17), an = (0.10 + 1.02 * r ** 0.9) * (0.9 + 0.12 * noise1(T * 0.7)), p = (1.3 + v * (0.36 - 0.13 * r)) * (0.55 + 0.5 * k) * wob, out = Math.cos(an) * p, up = Math.sin(an) * p * tall * (kind === 1 ? 0.8 : 1), fw = v * (0.50 - 0.22 * r) * (kind >= 2 ? 1.15 : 1), o = base + c;
        this.P.setXYZ(o, bx + sx * 0.03, by, bz + sz * 0.03); this.V.setXYZW(o, sx * out + fx * fw, up, sz * out + fz * fw, born); this.S.setXYZW(o, e.u, r, life, kind); this.C.setXYZW(o, col[0], col[1], col[2], clamp(0.35 + k * 0.75, 0, 1));
      }
    }
    e.on = true; e.x = x; e.y = y; e.z = z; this.dirty = true;
  }

  update(dt, camera, shadows) {
    this.now += dt; this.u.uNow.value = this.now; this.u.uEyeY.value = camera.matrixWorld.elements[13] + U.uOrigin.value.y; const l = shadows.lights[1].shadow; this.u.tS1.value = l.map ? l.map.depthTexture : null; this.u.uSM1.value.copy(l.matrix);
    const I = this.idx.array; let n = 0;
    for (let i = 0; i < EMIT; i++) { const e = this.e[i]; for (let q = 0; q < ROWS - 1; q++) { const h = (e.head - q + ROWS) % ROWS, p = (h - 1 + ROWS) % ROWS; if (this.now - e.birth[h] > e.life[h]) break; if (!e.join[h] || this.now - e.birth[p] > e.life[p] + 0.1) continue; const a = (i * ROWS + h) * COLS, b = (i * ROWS + p) * COLS; for (let c = 0; c < COLS - 1; c++) { I[n++] = a + c; I[n++] = b + c; I[n++] = a + c + 1; I[n++] = a + c + 1; I[n++] = b + c; I[n++] = b + c + 1; } } }
    this.g.setDrawRange(0, n); this.mesh.visible = n > 0 && !!l.map; this.live = n / 6; if (n) { this.idx.needsUpdate = true; if (this.dirty) for (const a of [this.P, this.V, this.S, this.C]) a.needsUpdate = true; this.dirty = false; }
  }
}
