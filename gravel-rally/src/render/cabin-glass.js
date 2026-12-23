// Looking out through dirty glass. The windows are drawn into two small pictures: what the dirt on them adds and hides, and how water on them
// bends the view. Both go over the finished picture of the outside, after motion blur, because the glass moves with you. Then everything
// nearer than the road is softened a little, as it is for an eye or a lens that is looking far ahead.
import * as THREE from 'three';
import { U, NOISE } from './shared.js';
import { ATL } from '../car/model.js';
import { CRACK } from '../car/glass.js';
import { PANE } from '../fx/screen.js';

const TRI = new THREE.BufferGeometry(); TRI.setAttribute('position', new THREE.BufferAttribute(new Float32Array([-1, -1, 0, 3, -1, 0, -1, 3, 0]), 3)); TRI.setAttribute('uv', new THREE.BufferAttribute(new Float32Array([0, 0, 2, 0, 0, 2]), 2));
const VS = 'varying vec2 vUv; void main(){ vUv = uv; gl_Position = vec4(position.xy,0.,1.); }', DEP = 'uniform highp sampler2D tDepth; uniform vec2 uNF; float viewZ(vec2 uv){ float d = textureLod(tDepth,uv,0.).r*2.-1.; return 2.*uNF.x*uNF.y/(uNF.y+uNF.x-d*(uNF.y-uNF.x)); }';

export class CabinGlass {
  constructor(renderer, pipe) {
    this.r = renderer; this.pipe = pipe; this.scene = new THREE.Scene(); this.scene.matrixWorldAutoUpdate = false; this.list = []; this.k = 1; const h = pipe.mHalf.uniforms, half = { type: THREE.HalfFloatType, depthBuffer: false, minFilter: THREE.LinearFilter, magFilter: THREE.LinearFilter, count: 2 }; this.half = half;
    this.u = { tDepth: pipe.camU.tDepth, uNF: pipe.camU.uNF, uPxG: { value: new THREE.Vector2() }, tSim: { value: null }, uSimOn: { value: 0 }, uPaneS: { value: new THREE.Vector4() }, tS0: h.tS0, uSM: h.uSM, uSunDir: U.uSunDir, uSunColor: U.uSunColor, uAmbient: U.uAmbient, uCarM: { value: new THREE.Matrix4() }, uCarI: { value: new THREE.Matrix4() }, uDashY: { value: 0.93 }, uFogK: { value: 0 }, uSnowK: { value: 0 }, uTime: U.uTime, uHeadC: U.uHeadC };
    const base = { depthTest: false, depthWrite: false, blending: THREE.NoBlending, vertexShader: VS };
    this.mPut = new THREE.ShaderMaterial({ ...base, uniforms: { tDepth: this.u.tDepth, uNF: this.u.uNF, tIn: { value: null }, tCol: { value: null }, tBend: { value: null }, uPx: { value: new THREE.Vector2() } }, fragmentShader: `varying vec2 vUv; ${DEP} uniform sampler2D tIn, tCol, tBend; uniform vec2 uPx;
      void main(){ vec4 g = textureLod(tCol,vUv,0.), b = textureLod(tBend,vUv,0.); vec2 uv = vUv; if(b.w > .02){ uv += b.xy; if(viewZ(uv) < 1.3) uv = vUv; } vec3 c = textureLod(tIn,uv,0.).rgb; float hz = b.z; if(hz > .02){ vec2 e = uPx*(2.+9.*hz); vec3 s = vec3(0.); float w = 0.; for(int i=0;i<8;i++){ float a = float(i)*.7854+.3; vec2 q = uv+vec2(cos(a),sin(a))*e*(i%2 == 0 ? 1. : .55); if(viewZ(q) > 1.3){ s += min(textureLod(tIn,q,0.).rgb,vec3(30.)); w += 1.; } } if(w > 0.) c = mix(c,s/w,min(1.,hz*1.6)); }
        gl_FragColor = vec4(c*(1.-g.a)+g.rgb,1.); }` });
    // Near things out of focus: each point gathers what its nearer, blurrier neighbours spill over it.
    this.mSoft = new THREE.ShaderMaterial({ ...base, uniforms: { tDepth: this.u.tDepth, uNF: this.u.uNF, tIn: { value: null }, uPx: { value: new THREE.Vector2() }, uAper: { value: 1 }, uN: { value: 18 } }, fragmentShader: `varying vec2 vUv; ${DEP} uniform sampler2D tIn; uniform vec2 uPx; uniform float uAper, uN;
      float coc(float z){ return z > 1.7 ? 0. : uAper*max(1./max(z,.16)-.50,0.); }
      void main(){ vec3 c = textureLod(tIn,vUv,0.).rgb; float z = viewZ(vUv), r0 = coc(z), R = max(r0,uAper*4.2); float any = r0; if(r0 < .4){ for(int i=0;i<6;i++){ float a = float(i)*1.0472; any = max(any,coc(viewZ(vUv+vec2(cos(a),sin(a))*R*.75*uPx))); } } if(any < .5){ gl_FragColor = vec4(c,1.); return; } R = max(any,1.);
        float n = fract(52.9829189*fract(dot(gl_FragCoord.xy,vec2(.06711056,.00583715))))*6.283; vec3 s = vec3(0.), bk = c; float w = 0., wb = 1.; for(int i=0;i<40;i++){ if(float(i) >= uN) break; float q = sqrt((float(i)+.5)/uN), a = float(i)*2.39996+n; vec2 uv = vUv+vec2(cos(a),sin(a))*q*R*uPx; float cz = coc(viewZ(uv)); vec3 t = min(textureLod(tIn,uv,0.).rgb,vec3(40.)); float k = smoothstep(q*R-.8,q*R+.8,cz)*step(.05,cz); s += t*k; w += k; if(cz < .05 && r0 < .05 && q*R < 1.2){ bk += t*0.; } }
        float al = clamp(w/uN*1.05,0.,1.); vec3 nr = w > 0. ? s/w : c; if(r0 > .05) gl_FragColor = vec4(w > 0. ? mix(c,nr,smoothstep(.4,1.2,r0)) : c,1.); else gl_FragColor = vec4(mix(c,nr,al),1.); }` });
    this.quad = new THREE.Mesh(TRI); this.quad.frustumCulled = false; this.qs = new THREE.Scene(); this.qs.add(this.quad); this.qc = new THREE.Camera();
  }
  _mat(S, q) { // q: the pane as the outside sees it, whose cracks and holes we share
    const m = new THREE.ShaderMaterial({ side: THREE.DoubleSide, depthTest: false, depthWrite: false, blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneMinusSrcAlphaFactor, blendSrcAlpha: THREE.OneFactor, blendDstAlpha: THREE.OneMinusSrcAlphaFactor, premultipliedAlpha: true, transparent: true, glslVersion: THREE.GLSL3, defines: { PANE: '' }, uniforms: { ...S, ...q.u, ...this.u },
      vertexShader: 'in vec3 aRest; in vec3 aRestN; in vec4 aPart; out vec3 vRest, vRestN, vW, vV; out vec4 vPart; void main(){ vRest = aRest; vRestN = aRestN; vPart = aPart; vec4 w = modelMatrix*vec4(position,1.); vW = w.xyz; vec4 v = viewMatrix*w; vV = v.xyz; gl_Position = projectionMatrix*v; }',
      fragmentShader: `#define varying in
layout(location=0) out highp vec4 oC; layout(location=1) out highp vec4 oB; in vec3 vW, vV; ${DEP} ${ATL} ${CRACK}
uniform sampler2D tSim; uniform float uSimOn, uDashY, uFogK, uSnowK, uTime; uniform vec4 uPaneS; uniform vec2 uPxG; uniform highp sampler2DShadow tS0; uniform mat4 uSM[3], uCarM, uCarI; uniform vec3 uSunDir, uSunColor, uAmbient, uHeadC;
// Specks thrown up and dried: round, of all sizes, a few drawn out by the wind.
float specks(vec2 p, float dens){ float m = 0.; vec2 w = vec2(vnoise(p*420.),vnoise(p*420.+31.))-.5; for(int k=0;k<3;k++){ float s = k == 0 ? 26. : k == 1 ? 62. : 150.; vec2 q = (p+w*.0016)*s+float(k)*5.3, i = floor(q), h = hash22(i+float(k)*7.1); float a = hash12(i+3.7), r = .06+.26*a*a*a, on = step(hash12(i+11.),dens*(k == 0 ? .30 : k == 1 ? .42 : .5)); vec2 d = fract(q)-(.34+.32*h); d.y *= mix(1.,.45,step(.8,h.x)); m = max(m,on*smoothstep(r,r*.62,length(d))*(.72+.28*a)); } return m; }
float sun_(vec3 w){ vec4 c = uSM[0]*vec4(w,1.); vec3 q = c.xyz/c.w; return max(abs(q.x-.5),abs(q.y-.5)) < .49 ? texture(tS0,vec3(q.xy,q.z-.0004)) : 1.; }
void main(){
  vec2 suv = gl_FragCoord.xy*uPxG; float zg = -vV.z; if(viewZ(suv) < zg-.006 || uGone > .5) discard; bool front = uKind < .5, side_ = !front && abs(vRestN.x) > .62;
  vec3 D = normalize(vW-cameraPosition), Nw = normalize((uCarM*vec4(vRestN,0.)).xyz); float px = length(fwidth(vRest)); vec2 q = front ? vec2(vRest.x,(vRest.y-uPaneS.y)*uPaneS.z) : side_ ? vec2(vRest.z,vRest.y) : vRest.xy, cq = side_ ? vec2(vRest.z,vRest.y) : vec2(vRest.x,vRest.y*uSlope);
  float S = sun_(vW+Nw*.05), fs = max(dot(D,uSunDir),0.); vec3 amb = env(D,5.2)*.55+uAmbient*.35; vec3 fwd = uSunColor*S*(.05+.42*pow(fs,5.)+2.6*pow(fs,42.)), light = amb+fwd;
  vec4 o = vec4(0.); vec2 bend = vec2(0.); float haze = 0.;
  // What has settled and dried on: a film with blotches, thickest where no wiper reaches, with a rim of dirt along the edge of each sweep.
  float sw = front ? wiped(vRest) : 0., bl = fbm2(q*7.+3.), fine = fbm2(q*46.), dirt = clamp(uDust*.42+uDirt*.75,0.,1.2), edge = front ? sw*(1.-sw)*4. : 0.; float rim = front ? smoothstep(.10,.0,min(min(vRest.y-uPaneS.y-.02,1.),.66-abs(vRest.x)))*.5 : smoothstep(1.06,.985,vRest.y)*.35;
  float film = (.035+dirt*.50*(.35+1.1*bl)*(.65+.6*fine)+rim*(.10+dirt*.4)*(.5+fine))*(front ? mix(1.,.10,sw) : .62) + edge*(.03+dirt*.38)*(.4+fine);
  if(front){ // Arcs left by the rubber
    for(int k=0;k<2;k++){ vec2 d = vec2(vRest.x-(k == 0 ? uWip.x : uWip.y),(vRest.y-uWip.z)*uSlope); d.x *= sign(uWip.w); float r = length(d), a = atan(d.y,d.x), in_ = smoothstep(.10,.13,r)*smoothstep(abs(uWip.w),abs(uWip.w)-.012,r)*smoothstep(0.,.05,a)*smoothstep(1.86,1.80,a); if(in_ <= 0.) continue;
      float s1 = vnoise(vec2(r*95.,2.+float(k)*7.))*.6+vnoise(vec2(r*310.,a*1.3+float(k)*3.))*.4; film += in_*smoothstep(.52,.92,s1)*(.03+.16*min(dirt,.8))*(.5+.8*vnoise(vec2(a*5.,r*30.)));
      // Hair-fine scratches along the same arcs: they only show where they lie across the line to the sun.
      float sc = smoothstep(.70,.97,vnoise(vec2(r*720.,floor(a*2.)+float(k)*11.)))*smoothstep(.0016,.0004,px); vec3 tg = normalize((uCarM*vec4(-sin(a)*sign(uWip.w),cos(a)/uSlope,0.,0.)).xyz); vec3 toS = normalize(uSunDir-D*dot(uSunDir,D)+1e-5); float al = pow(1.-abs(dot(tg,toS)),14.); o.rgb += in_*sc*al*uSunColor*S*pow(fs,5.)*.34; } }
  vec3 dc = mix(uDustCol,uMudCol*1.4,clamp(uDirt/(uDirt+uDust+.05),0.,1.))*2.3+.05; film = clamp(film,0.,.90); o.rgb += dc*light*film; o.a = film*.80; haze = film*.9;
  // Splashes that dried where they hit
  float sp = specks(q,clamp(uDirt*.85,0.,.8)*(front ? 1.-sw*.93 : .75)*(.4+1.2*bl)); if(sp > .01){ vec3 mc = uMudCol*light*.75; o.rgb = mix(o.rgb,mc,sp*.93); o.a = mix(o.a,1.,sp*.93); }
  if(front || !side_){ vec4 b = bugs(cq); b.a *= front ? 1.-sw*.55 : 1.; o.rgb = mix(o.rgb,b.rgb*light*1.1,b.a*.9); o.a = mix(o.a,1.,b.a*.9); }
  // Snow packed round the edges, mist from two people breathing hard
  if(uSnowK > .02 && !side_){ float e = front ? 1.-sw : 1., k = smoothstep(.42,.62,(vnoise(q*13.)*.5+fine*.5)*.55+e*rim*1.5+uSnowK*.42*e-.10)*e*smoothstep(.0,.25,uSnowK); o.rgb = mix(o.rgb,(env(D,5.)*.42+uAmbient*.6+fwd*.35)*vec3(.80,.86,.95)*(.8+.3*fine),k*.96); o.a = mix(o.a,1.,k*.96); haze *= 1.-k; }
  if(uFogK > .02){ float e = front ? smoothstep(.20,.0,vRest.y-uPaneS.y-.02+.05*bl)+smoothstep(.40,.66,abs(vRest.x))*.8 : smoothstep(1.20,1.0,vRest.y+.06*bl); float k = clamp(e*uFogK*(.7+.5*fine),0.,.8); o.rgb = o.rgb*(1.-k*.7)+(env(D,5.)*.5+uAmbient*.35+fwd*.4)*k*.62; o.a = mix(o.a,1.,k*.62); haze = max(haze,k); }
  // Water and fresh mud
  if(front && uSimOn > .5){ vec2 g = vec2(.5-vRest.x/(2.*uPaneS.x),q.y/uPaneS.w); vec4 s = textureLod(tSim,g,0.); bend += s.xy*.060; vec3 T = exp(-s.z*vec3(2.6,3.0,3.6)); float ma = 1.-T.g; vec3 mc = uMudCol*1.5*light*(.55+1.6*clamp(s.x*.5-s.y,-.25,.6)) + uMudCol*fwd*.8*T.r; o.rgb = mix(o.rgb,mc,ma); o.a = mix(o.a,1.,ma); float wf = clamp(s.w,0.,.6); o.rgb += light*vec3(.92,.96,1.)*wf*.08; o.a = max(o.a,wf*.22); haze = max(haze,wf*.8); float gl = smoothstep(.25,.8,length(s.xy)); o.rgb += (env(D+vec3(0.,.5,0.),4.)*.07+uSunColor*S*(.006+.16*pow(fs,8.)))*gl*(1.-ma); }
  else if(uBeads > .02){ vec2 g = beads(side_ ? vRest.zy : vec2(vRest.x,cq.y),1.,px)*uBeads; bend += g*.020; o.rgb += env(D+vec3(0.,.5,0.),3.)*.10*smoothstep(.3,1.2,length(g)); }
  // Cracks: white where they catch the light, and every splinter leans its own way
  vec2 h1 = side_ ? uHitA.zy : vec2(uHitA.x,uHitA.y*uSlope), h2 = side_ ? uHitB.zy : vec2(uHitB.x,uHitB.y*uSlope); vec3 w1 = web(cq-h1,uHitA.w,.37+h1.x,px), w2 = web(cq-h2,uHitB.w,.71+h2.y,px); float craze = uCraze*(front ? smoothstep(.75,.15,length(cq-h1)) : 1.), cr = max(w1.x,w2.x); vec2 crm = vec2(0.); if(uCraze > .02){ crm = crumbs(cq,px); cr = max(cr,crm.x*craze*.8); } if(cr > .01 || uHitA.w > .01){ bend += (w1.yz+w2.yz)*.012+(crm.y-.5)*.02*craze; vec3 wc = vec3(.62,.68,.68)*(amb*1.1+fwd*1.3+uSunColor*S*.10); o.rgb = mix(o.rgb,wc,cr*.85); o.a = mix(o.a,1.,cr*.80); haze = max(haze,craze*.6); }
  // The strip along the top, and what else is printed on the glass, from behind
  vec2 auv = atlasUv(vRest,normalize(vRestN)); float ap = px*PPMS; vec4 mk = textureGrad(tMask,auv,vec2(ap,0.),vec2(0.,ap)); if(mk.r < .5){ vec3 pc = textureGrad(tPaint,auv,vec2(ap,0.),vec2(0.,ap)).rgb; float a = front && vRest.y > 1.2 && max(pc.r,max(pc.g,pc.b)) < .75 ? .66 : .93; o.rgb = o.rgb*.25+pc*(amb*.50+uSunColor*S*.10+fwd*.14); o.a = a; bend *= .2; }
  // The top of the dash, mirrored faintly in the glass above it
  vec3 rw = reflect(D,Nw), rc = (uCarI*vec4(rw,0.)).xyz; float ci = abs(dot(D,Nw)), F = .035+.965*pow(1.-ci,5.); if(front && rc.y < -.02){ float t = (uDashY-vRest.y)/rc.y; vec3 h = vRest+rc*t; if(t > 0. && h.z > .30 && h.z < .95 && abs(h.x) < .66){ float s2 = sun_((uCarM*vec4(h,1.)).xyz+uSunDir*.02), nd = max(dot(uSunDir,(uCarM*vec4(0.,1.,0.,0.)).xyz),0.), gr = .75+.5*vnoise(h.xz*40.); o.rgb += F*(1.-o.a*.6)*gr*(vec3(.075,.072,.070)+uDustCol*uDust*.10)*(uSunColor*s2*nd*.32+env(vec3(0.,1.,0.),6.)*.10); } }
  oC = vec4(o.rgb,clamp(o.a,0.,1.)); oB = vec4(bend,clamp(haze,0.,1.),1.);
}` }); return m;
  }
  /** Follow this car's windows. */
  fit(model) { for (const o of this.list) { this.scene.remove(o.m); o.m.material.dispose(); } this.list = []; const id = model.spec.id, p = PANE[id]; this.model = model; this.u.uPaneS.value.set(p.hx, p.y0, p.slope, p.len); this.u.uDashY.value = id === 'wrc' ? 0.95 : 0.93;
    for (const [k, q] of Object.entries(model.panes)) { if (!/^glass[FDR]/.test(k)) continue; const m = new THREE.Mesh(q.m.geometry, this._mat(model.S, q)); m.frustumCulled = false; m.matrixAutoUpdate = m.matrixWorldAutoUpdate = false; m.userData.src = q.m; m.renderOrder = k === 'glassF' ? 1 : 0; this.scene.add(m); this.list.push({ m, q }); } }
  /** From a finished picture of the outside and the cabin to what the driver sees. Returns the target it is in. */
  apply(src, other, camera, sim) {
    const r = this.r, P = this.pipe, W = P.W, H = P.H, k = P.q.ultra ? 1 : 2, w = Math.round(W / k), h = Math.round(H / k); if (!this.rt || this.rt.width !== w || this.rt.height !== h) { this.rt && this.rt.dispose(); this.rt = new THREE.WebGLRenderTarget(w, h, this.half); } const u = this.u; u.uPxG.value.set(1 / w, 1 / h); u.tSim.value = sim; u.uSimOn.value = sim ? 1 : 0; const B = this.model.body.matrixWorld; u.uCarM.value.copy(B); u.uCarI.value.copy(B).invert();
    let any = false; for (const { m, q } of this.list) { let on = q.u.uGone.value < 0.5, o = m.userData.src; for (let a = o; a; a = a.parent) if (!a.visible) on = false; m.visible = on; any ||= on; m.matrixWorld.copy(o.matrixWorld); }
    const cc = r.getClearColor(this._c || (this._c = new THREE.Color())), ca = r.getClearAlpha(); r.setClearColor(0, 0); r.setRenderTarget(this.rt); r.clear(); if (any) r.render(this.scene, camera); r.setClearColor(cc, ca);
    const q = this.mPut.uniforms; q.tIn.value = src.texture; q.tCol.value = this.rt.textures[0]; q.tBend.value = this.rt.textures[1]; q.uPx.value.set(1 / W, 1 / H); this._draw(this.mPut, other); [src, other] = [other, src];
    if (P.q.sim !== 'low' && this.k > 0) { const s = this.mSoft.uniforms; s.tIn.value = src.texture; s.uPx.value.set(1 / W, 1 / H); s.uAper.value = this.k * H / 1080 * 1.45; s.uN.value = P.fine ? 40 : P.q.ultra ? 24 : 14; this._draw(this.mSoft, other); src = other; }
    return src;
  }
  _draw(m, to) { this.quad.material = m; this.r.setRenderTarget(to); this.r.render(this.qs, this.qc); }
}
