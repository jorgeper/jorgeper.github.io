// Frame pipeline: reflection -> solid scene (HDR, MSAA) -> occlusion + sun shafts -> haze -> particles
// -> motion blur -> bloom -> eye adaptation -> film grade -> edge smoothing.
import * as THREE from 'three';
import { Dazzle, LAMP_FS, LAMP_VS } from './dazzle.js';
import { U, FOG, LAMPS } from './shared.js';

const TRI = new THREE.BufferGeometry();
TRI.setAttribute('position', new THREE.BufferAttribute(new Float32Array([-1, -1, 0, 3, -1, 0, -1, 3, 0]), 3));
const VS = 'varying vec2 vUv; void main(){ vUv = position.xy*.5+.5; gl_Position = vec4(position.xy,0.,1.); }';
const DEPTH = /* glsl */`
uniform sampler2D tDepth; uniform mat4 uInvProj, uInvView; uniform vec2 uNF;
float viewZ(vec2 uv){ float d = textureLod(tDepth,uv,0.).r; return uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x)); }
vec3 viewPos(vec2 uv, float z){ vec4 v = uInvProj*vec4(uv*2.-1.,1.,1.); return v.xyz/v.z*-z; }
float ign(vec2 p){ return fract(52.9829189*fract(dot(p,vec2(.06711056,.00583715)))); }
`;
const pass = (fs, uniforms, extra) => new THREE.ShaderMaterial({ vertexShader: VS, fragmentShader: fs, uniforms, depthTest: false, depthWrite: false, toneMapped: false, ...extra });
const HALF = { type: THREE.HalfFloatType, format: THREE.RGBAFormat, depthBuffer: false, generateMipmaps: false, minFilter: THREE.LinearFilter, magFilter: THREE.LinearFilter };

export class Pipeline {
  constructor(renderer, quality) {
    this.tailC = { value: new THREE.Color(0, 0, 0) }; const dz = this.dazzle = new Dazzle(), lampU = { uLampS: dz.uS, uLampM: dz.uM, uLampC: dz.uC };
    this.r = renderer; this.q = quality; this.scale = 1;
    this.quad = new THREE.Mesh(TRI); this.quad.frustumCulled = false;
    this.qs = new THREE.Scene(); this.qs.add(this.quad); this.qc = new THREE.Camera();
    this.prevVP = new THREE.Matrix4(); this.vp = new THREE.Matrix4(); this.carPrev = new THREE.Matrix4();
    this.shake = 0; this.glare = 0;      // how strongly the sun dazzles the lens
    const cam = this.camU = { tDepth: { value: null }, uInvProj: { value: new THREE.Matrix4() }, uInvView: { value: new THREE.Matrix4() }, uNF: { value: new THREE.Vector2() } };
    const fog = { uFogColor: U.uFogColor, uFogSun: U.uFogSun, uSunDir: U.uSunDir, uFogDensity: U.uFogDensity, uFogHeight: U.uFogHeight, uFogFall: U.uFogFall };
    this.fogU = fog;

    // Half resolution: rgb = sunlit haze along the ray, a = ambient occlusion.
    this.mHalf = pass(/* glsl */`
      varying vec2 vUv; ${DEPTH} ${LAMPS}
      uniform highp sampler2DShadow tS0, tS1, tS2, tHS; uniform mat4 uHSM; uniform float uHeadS, uHaze; uniform mat4 uSM[3]; uniform vec3 uSunDir, uSunColor; uniform vec2 uPx; uniform float uFrame, uShaft, uFogHeight, uEyeY, uUltra; uniform vec3 uCloud; uniform mat4 uProj; uniform vec4 uDust[8]; uniform vec3 uDustCol;
      float sh(vec3 w){
        vec4 c = uSM[0]*vec4(w,1.); vec3 q = c.xyz/c.w; if(max(abs(q.x-.5),abs(q.y-.5))<.49) return texture(tS0,vec3(q.xy,q.z-.0002));
        c = uSM[1]*vec4(w,1.); q = c.xyz/c.w; if(max(abs(q.x-.5),abs(q.y-.5))<.49) return texture(tS1,vec3(q.xy,q.z-.0004));
        c = uSM[2]*vec4(w,1.); q = c.xyz/c.w; if(max(abs(q.x-.5),abs(q.y-.5))<.49) return texture(tS2,vec3(q.xy,q.z-.001)); return 1.; }
      float cH(vec2 p){ vec3 q = fract(vec3(p.xyx)*.1031); q += dot(q,q.yzx+33.33); return fract((q.x+q.y)*q.z); }
      float cN(vec2 p){ vec2 i = floor(p), f = fract(p); f = f*f*(3.-2.*f); return mix(mix(cH(i),cH(i+vec2(1,0)),f.x),mix(cH(i+vec2(0,1)),cH(i+vec2(1,1)),f.x),f.y); }
      float sky_(vec3 w){ return uCloud.z < .01 ? 1. : 1.-uCloud.z*smoothstep(.51,.71,cN(w.xz*.0052+uCloud.xy)*.68+cN(w.xz*.014+uCloud.xy*2.7+5.)*.32); }
      void main(){
        float z = viewZ(vUv); vec3 P = viewPos(vUv,z); float n = ign(gl_FragCoord.xy + 5.588238*mod(uFrame,8.));
        // Occlusion: how much of the sky above each point is hidden by nearby geometry.
        float ao = 1.;
        if(uUltra > .5){
          // Shadows too small for the shadow maps: walk from here towards the sun and see whether anything on screen is in the way.
          if(z < 70. && uSunColor.r > .05){
            vec3 L = (vec4(uSunDir,0.)*uInvView).xyz; float len = .16+.022*z, hit = 0.; vec3 Q = P*(1.-.0015); 
            for(int i=0;i<14;i++){ float t = (float(i)+n+.4)/14.; vec3 q = Q+L*len*t; vec4 c = uProj*vec4(q,1.); vec2 uv = c.xy/c.w*.5+.5; if(uv.x < 0. || uv.x > 1. || uv.y < 0. || uv.y > 1.) break;
              float dz = -q.z-viewZ(uv); if(dz > .006+.0018*z && dz < .10+.02*z){ hit = 1.-t*t; break; } }
            if(hit > 0.){ vec3 w = (uInvView*vec4(P,1.)).xyz; hit *= sh(w)*(1.-smoothstep(45.,70.,z)); } ao = 1.-hit; }
        } else if(z < 90.){
          vec3 dx = dFdx(P), dy = dFdy(P);
          vec3 Px1 = viewPos(vUv+vec2(uPx.x,0.),viewZ(vUv+vec2(uPx.x,0.)))-P, Px0 = P-viewPos(vUv-vec2(uPx.x,0.),viewZ(vUv-vec2(uPx.x,0.)));
          vec3 Py1 = viewPos(vUv+vec2(0.,uPx.y),viewZ(vUv+vec2(0.,uPx.y)))-P, Py0 = P-viewPos(vUv-vec2(0.,uPx.y),viewZ(vUv-vec2(0.,uPx.y)));
          vec3 N = normalize(cross(abs(Px1.z)<abs(Px0.z)?Px1:Px0, abs(Py1.z)<abs(Py0.z)?Py1:Py0));
          float R = .85, rad = clamp(R*uProj[1][1]*.5/z, 3.*uPx.y, .22), occ = 0.;
          for(int i=0;i<12;i++){
            float a = (float(i)+n)*2.39996, r = sqrt((float(i)+.5)/12.)*rad;
            vec2 o = vec2(cos(a)*uPx.x/uPx.y, sin(a))*r; vec2 uv = vUv+o;
            vec3 S = viewPos(uv,viewZ(uv))-P; float d = length(S);
            occ += max(dot(S/d,N)-.12,0.)*smoothstep(R*1.9,R*.35,d);
          }
          ao = clamp(1.-occ/12.*2.3,0.,1.); ao = mix(ao,1.,smoothstep(50.,90.,z));
        }
        vec3 lit = vec3(0.);
        if(uShaft > 0.){
          vec3 dirV = normalize(P), dir = (uInvView*vec4(dirV,0.)).xyz, eye = uInvView[3].xyz;
          float len = min(length(P), 170.); const int NS = 22; float acc = 0.; vec3 dst = vec3(0.);
          for(int i=0;i<NS;i++){
            float t0 = float(i)/float(NS), t = (float(i)+n)/float(NS); t = t*t; float dt = (2.*(float(i)+n)/float(NS))/float(NS)*len;
            vec3 w = eye+dir*t*len; float s = sh(w)*sky_(w);
            float dens = exp(-max(w.y+uEyeY-uFogHeight,0.)*.045)*(1.-t*.35);
            acc += s*dens*dt;
            float du = 0.; for(int k=0;k<8;k++){ vec3 q = w-uDust[k].xyz; du += uDust[k].w*exp(-dot(q,q)*.06); }
            dst += du*dt*(s*uSunColor*.085+.05)*uDustCol;
          }
          float c = max(dot(dir,uSunDir),0.); float ph = .06+.32*pow(c,3.)+.9*pow(c,14.);
          lit = uSunColor*acc*ph*uShaft + dst*(.5+.7*pow(c,3.));
          lit /= 1.+max(lit.r,max(lit.g,lit.b))*1.5;                       // light in the air can glow, but never drown the picture
        }
        // Lamp beams hanging in the damp air, cut by whatever stands in them.
        if(uHaze > 0.){
          vec3 dir = (uInvView*vec4(normalize(P),0.)).xyz, eye = uInvView[3].xyz; float len = min(length(P), 75.); vec3 acc = vec3(0.);
          for(int i=0;i<18;i++){ float t = (float(i)+n)/18.; float dt = 2.*t/18.*len; vec3 w = eye+dir*t*t*len, l = lampsAt(w);
            if(uHeadS > .5){ vec4 c = uHSM*vec4(w,1.); vec3 q = c.xyz/c.w; if(c.w > 0. && max(abs(q.x-.5),abs(q.y-.5)) < .5) l *= .12+.88*texture(tHS,vec3(q.xy,q.z-.0006)); }
            float du = 0.; for(int k=0;k<8;k++){ vec3 q = w-uDust[k].xyz; du += uDust[k].w*exp(-dot(q,q)*.06); }
            acc += l*(uHaze*exp(-max(w.y+uEyeY-uFogHeight,0.)*.05)+du*2.2)*dt; }
          lit += acc;
        }
        gl_FragColor = vec4(lit, ao);
      }`, { ...cam, tS0: { value: null }, tS1: { value: null }, tS2: { value: null }, uSM: { value: [new THREE.Matrix4(), new THREE.Matrix4(), new THREE.Matrix4()] },
      uSunDir: U.uSunDir, uSunColor: U.uSunColor, uPx: { value: new THREE.Vector2() }, uFrame: { value: 0 }, uShaft: { value: 0.0016 }, uFogHeight: U.uFogHeight, uEyeY: { value: 0 }, uProj: { value: new THREE.Matrix4() },
      tHS: { value: null }, uHSM: { value: new THREE.Matrix4() }, uHeadS: { value: 0 }, uHaze: { value: 0 }, uUltra: { value: quality.ultra ? 1 : 0 }, uCloud: U.uCloud, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: this.tailC,
      uDust: { value: Array.from({ length: 8 }, () => new THREE.Vector4()) }, uDustCol: { value: new THREE.Color(0.8, 0.68, 0.5) } });

    // Ultra: light bounced from what is near by, and how much of the sky each point can see. Screen space indirect
    // lighting with a visibility bitmask (Therrien, Levesque and Gilet 2023): 32 sectors round each point, so light passes behind thin things.
    this.mGI = pass(/* glsl */`
      varying vec2 vUv; ${DEPTH} uniform sampler2D tScene; uniform mat4 uProj; uniform vec2 uPx; uniform float uFrame;
      float pop(uint v){ v = v-((v>>1u)&0x55555555u); v = (v&0x33333333u)+((v>>2u)&0x33333333u); return float((((v+(v>>4u))&0x0F0F0F0Fu)*0x01010101u)>>24u); }
      void main(){
        float z = viewZ(vUv); if(z > 150.){ gl_FragColor = vec4(0.,0.,0.,1.); return; } vec3 P = viewPos(vUv,z), V = normalize(-P);
        vec2 ox = vec2(uPx.x,0.), oy = vec2(0.,uPx.y); vec3 a1 = viewPos(vUv+ox,viewZ(vUv+ox))-P, a0 = P-viewPos(vUv-ox,viewZ(vUv-ox)), b1 = viewPos(vUv+oy,viewZ(vUv+oy))-P, b0 = P-viewPos(vUv-oy,viewZ(vUv-oy));
        vec3 N = normalize(cross(abs(a1.z)<abs(a0.z)?a1:a0, abs(b1.z)<abs(b0.z)?b1:b0)); P += N*.004*z*.2;
        float n = ign(gl_FragCoord.xy+5.588238*mod(uFrame,8.)), n2 = fract(n*7.13+.37), rad = clamp(2.6*uProj[1][1]*.5/z, 6.*uPx.y, .34), ao = 0.; vec3 gi = vec3(0.);
        for(int s=0;s<2;s++){
          float ph = (float(s)+n)*1.5707963; vec3 om = vec3(cos(ph),sin(ph),0.), od = om-V*dot(om,V), ax = normalize(cross(om,V)), pn = N-ax*dot(N,ax); float pl = max(length(pn),1e-4), na = sign(dot(od,pn))*acos(clamp(dot(pn,V)/pl,0.,1.)); uint mask = 0u;
          for(int k=0;k<2;k++){ float sd = k == 0 ? 1. : -1.;
            for(int j=0;j<7;j++){ float t = (float(j)+n2)/7.; t = t*t+.012; vec2 uv = vUv+sd*om.xy*vec2(uPx.x/uPx.y,1.)*t*rad; if(uv.x < 0. || uv.x > 1. || uv.y < 0. || uv.y > 1.) break;
              vec3 d = viewPos(uv,viewZ(uv))-P; vec3 dn = normalize(d); vec2 fb = acos(clamp(vec2(dot(dn,V),dot(normalize(d-V*.45),V)),-1.,1.)); fb = clamp((sd*fb-na+1.5707963)/3.1415927,0.,1.); if(sd < 0.) fb = fb.yx;
              uint lo = uint(fb.x*32.), cn = uint(floor((fb.y-fb.x)*32.+.5)); if(cn == 0u || lo > 31u) continue; uint bits = (cn > 31u ? 0xFFFFFFFFu : ((1u<<cn)-1u))<<lo, fresh = bits&~mask; mask |= bits;
              if(fresh != 0u) gi += min(textureLod(tScene,uv,0.).rgb,vec3(5.))*(pop(fresh)/32.)*max(dot(N,dn),0.)*pl; } }
          ao += 1.-pop(mask)/32.; }
        float fd = smoothstep(150.,90.,z); gl_FragColor = vec4(gi*.5*fd, mix(1.,ao*.5,fd)); }`, { ...cam, tScene: { value: null }, uProj: this.mHalf.uniforms.uProj, uPx: this.mHalf.uniforms.uPx, uFrame: this.mHalf.uniforms.uFrame });

    // Focus on the car while the rest melts away: for the menu, the trackside cameras and the slow look at a wreck.
    this.mDof = pass(/* glsl */`
      varying vec2 vUv; ${DEPTH} uniform sampler2D tIn; uniform vec2 uPx; uniform float uFocus, uAper, uN, uBlades, uSq, uCat;
      float coc(float z){ return clamp(abs(z-uFocus)-1.6,0.,1e4)/max(z,.5)*uAper; }
      void main(){ float z = viewZ(vUv), r = min(coc(z),uAper), mx = uAper*.95; vec2 cat = (vUv-.5)*uCat; vec3 s = textureLod(tIn,vUv,0.).rgb; float w = 1.; float n = ign(gl_FragCoord.xy)*6.283; r = max(r,.5);
        // The iris has blades, an anamorphic lens squeezes it to an oval, and the barrel clips it towards the corners.
        for(int i=0;i<110;i++){ if(float(i) >= uN) break; float q = sqrt((float(i)+.5)/uN), a = float(i)*2.39996+n; vec2 o = vec2(cos(a),sin(a))*q; if(uBlades > 2.5) o *= mix(1.,cos(3.14159/uBlades)/cos(mod(a+.3,6.28318/uBlades)-3.14159/uBlades),.85); if(length(o+cat) > 1.) continue; q *= mx; vec2 uv = vUv+o*mx*vec2(uSq,1.)*uPx; float zs = viewZ(uv), c = min(coc(zs),uAper); float k = smoothstep(q-1.,q+1.,zs > z ? min(c,r) : c); vec3 t = min(textureLod(tIn,uv,0.).rgb,vec3(24.)); k *= 1.+dot(t,vec3(.12)); s += t*k; w += k; }
        gl_FragColor = vec4(s/w,1.); }`, { ...cam, tIn: { value: null }, uPx: { value: new THREE.Vector2() }, uFocus: { value: 6 }, uAper: { value: 0 }, uN: { value: 40 }, uBlades: { value: 0 }, uSq: { value: 1 }, uCat: { value: 0.7 } });

    // Sand or snow blown along the ground, seen as light through a thin moving layer. rgb: what it adds, a: what it hides.
    this.mWind = pass(/* glsl */`
      varying vec2 vUv; ${DEPTH} ${LAMPS} uniform highp sampler2DShadow tS0, tS1, tS2; uniform mat4 uSM[3]; uniform vec3 uSunDir, uSunColor, uAmbient; uniform float uFrame, uGT, uTime, uN; uniform vec4 uBlow, uPlane, uMist; uniform vec2 uPlaneAt, uOrg;
      float sh(vec3 w){ vec4 c = uSM[0]*vec4(w,1.); vec3 q = c.xyz/c.w; if(max(abs(q.x-.5),abs(q.y-.5))<.49) return texture(tS0,vec3(q.xy,q.z-.0002)); c = uSM[1]*vec4(w,1.); q = c.xyz/c.w; if(max(abs(q.x-.5),abs(q.y-.5))<.49) return texture(tS1,vec3(q.xy,q.z-.0004)); c = uSM[2]*vec4(w,1.); q = c.xyz/c.w; if(max(abs(q.x-.5),abs(q.y-.5))<.49) return texture(tS2,vec3(q.xy,q.z-.001)); return 1.; }
      float cH(vec2 p){ vec3 q = fract(vec3(p.xyx)*.1031); q += dot(q,q.yzx+33.33); return fract((q.x+q.y)*q.z); }
      float cN(vec2 p){ vec2 i = floor(p), f = fract(p); f = f*f*(3.-2.*f); return mix(mix(cH(i),cH(i+vec2(1,0)),f.x),mix(cH(i+vec2(0,1)),cH(i+vec2(1,1)),f.x),f.y); }
      float plane(vec2 p){ return uPlane.x+dot(p-uPlaneAt,uPlane.yz); }
      void main(){
        float z = viewZ(vUv); vec3 P = viewPos(vUv,z); float L = length(P), T = min(L,uMist.x > .02 ? 170. : 95.), n = ign(gl_FragCoord.xy+5.588238*mod(uFrame,8.)); vec3 dir = (uInvView*vec4(P/L,0.)).xyz, eye = uInvView[3].xyz, hit = eye+dir*L;
        float g0 = plane(eye.xz), hill = smoothstep(230.,110.,L)*smoothstep(1.5,4.,abs(hit.y-plane(hit.xz))), Hs = uBlow.w; const vec2 W = vec2(.894,.447); vec3 acc = vec3(0.); float tr = 1.;
        float c = max(dot(dir,uSunDir),0.), ph = .15+.34*pow(c,3.)+1.1*pow(c,16.); vec3 base = mix(vec3(.80,.45,.235),vec3(.90,.94,1.),step(uBlow.x,uBlow.y));
        float phM = .11+.40*pow(c,4.)+1.35*pow(c,24.), top = max(uBlow.z > .01 ? Hs*7. : 0., uMist.x > .02 ? uMist.y*4.5 : 0.);
        for(int i=0;i<32;i++){ if(float(i) >= uN) break; float t = (float(i)+n)/uN, s = t*t*T, dt = 2.*t/uN*T; vec3 w = eye+dir*s; float g = mix(plane(w.xz),mix(g0,hit.y,s/L),hill), h = max(w.y-g,0.); if(h > top) continue;
          vec2 q = w.xz+uOrg; float u = dot(q,W), v = dot(q,vec2(-W.y,W.x)); v += 2.2*(cN(vec2(u*.05-uGT*.3,v*.09))-.5);
          // Mist: great slow banks with ragged tops, thinning as they rise.
          float ml = 0.; if(uMist.x > .02){ vec2 mq = q*.0115; float big = cN(mq+vec2(uTime*.009,3.))*.62+cN(mq*2.9-uTime*.012)*.38, rag = cN(vec2(u*.05-uTime*.055,v*.062+h*.13))*.6+cN(vec2(u*.17-uTime*.10,v*.19-h*.28))*.4; ml = uMist.x*(.07+.93*smoothstep(.36,.70,big))*(.22+1.25*rag*rag)*exp(-h/(uMist.y*(.55+.9*rag)))*.036*smoothstep(1.,9.,s); }
          float sheet = cN(vec2(u*.055-uGT*.42,v*.12)), streak = cN(vec2(u*.17-uGT*1.55,v*1.05+h*.5)), fine = cN(vec2(u*.55-uGT*5.2,v*2.7+h*1.7)); float d = smoothstep(.42,.92,sheet*.62+streak*.38)*(.35+.9*streak)*(.55+.75*fine);
          float dens = uBlow.z*(d*exp(-h/Hs)*.20+.012*exp(-h/(Hs*3.2))*(.4+sheet))*smoothstep(1.5,7.,s)*step(s,95.), all = dens+ml, a = 1.-exp(-all*dt); if(a < .0005) continue; float S = sh(w), km = ml/all;
          acc += tr*a*(mix(base,vec3(.93,.96,1.),km)*(uAmbient*mix(1.05,1.25,km)+uSunColor*S*mix(ph,phM,km)+lampsAt(w)*mix(.22,.34,km))); tr *= 1.-a; }
        gl_FragColor = vec4(acc,1.-tr); }`, { ...cam, uMist: U.uMist, uTime: U.uTime, uN: { value: quality.ultra ? 14 : quality.sim === 'high' ? 10 : 6 }, tS0: this.mHalf.uniforms.tS0, tS1: this.mHalf.uniforms.tS1, tS2: this.mHalf.uniforms.tS2, uSM: this.mHalf.uniforms.uSM, uSunDir: U.uSunDir, uSunColor: U.uSunColor, uAmbient: U.uAmbient, uFrame: this.mHalf.uniforms.uFrame, uGT: U.uGT, uBlow: U.uBlow, uPlane: U.uPlane, uPlaneAt: U.uPlaneAt, uOrg: U.uOrg, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: this.tailC });

    this.mBlur = pass(/* glsl */`
      varying vec2 vUv; ${DEPTH} uniform sampler2D tIn; uniform vec2 uDir;
      void main(){ float z = viewZ(vUv); vec4 s = vec4(0.); float w = 0.;
        for(int i=-3;i<=3;i++){ vec2 uv = vUv+uDir*float(i); float k = exp(-float(i*i)*.11)*exp(-abs(viewZ(uv)-z)/(z*.03+.05)); s += textureLod(tIn,uv,0.)*k; w += k; }
        gl_FragColor = s/w; }`, { ...cam, tIn: { value: null }, uDir: { value: new THREE.Vector2() } });

    this.mComp = pass(/* glsl */`
      varying vec2 vUv; ${DEPTH} ${FOG}
      uniform sampler2D tScene, tHalf, tGI, tWind; uniform float uWindOn; uniform vec4 uBlow; uniform vec2 uPxH; uniform float uEyeY, uUltra, uHeat, uTime; uniform vec3 uSunColor, uAmbient;
      void main(){
        float z = viewZ(vUv); vec4 c;
        // Air shimmering over hot ground, strongest just under the horizon.
        if(uHeat > .01 && z > 40.){ vec3 r = (uInvView*vec4(normalize(viewPos(vUv,1.)),0.)).xyz; float h = uHeat*smoothstep(40.,260.,z)*smoothstep(.085,.0,abs(r.y+.012)); float a = vUv.y*340.-uTime*7.; vec2 q = vec2(sin(a+sin(vUv.x*60.+uTime*2.)*2.), sin(a*.61+vUv.x*90.+uTime*3.1)); vec2 uv = vUv+q*h*vec2(.0011,.0016); c = textureLod(tScene, viewZ(uv) > 30. ? uv : vUv, 0.); c.a = textureLod(tScene,vUv,0.).a; }
        else c = textureLod(tScene,vUv,0.);
        // Depth-aware upsample so shafts and occlusion keep hard edges.
        vec4 h = vec4(0.), gi = vec4(0.), wi = vec4(0.); float w = 0.;
        for(int j=0;j<2;j++) for(int i=0;i<2;i++){ vec2 uv = (floor(vUv/uPxH-.5)+vec2(i,j)+.5)*uPxH; float k = 1./(.02+abs(viewZ(uv)-z)/z); h += textureLod(tHalf,uv,0.)*k; if(uUltra > .5) gi += textureLod(tGI,uv,0.)*k; if(uWindOn > .5) wi += textureLod(tWind,uv,0.)*k; w += k; }
        h /= w; gi /= w; wi /= w;
        vec3 P = viewPos(vUv,z); vec3 dir = normalize((uInvView*vec4(P,0.)).xyz); float dist = length(P);
        float lum = dot(c.rgb,vec3(.3,.59,.11));
        if(uUltra > .5){
          float mxc = max(c.r,max(c.g,c.b)), sun = dot(uSunColor,vec3(.33)), amb = dot(uAmbient,vec3(.33))*2.6+.01; vec3 al = c.rgb/max(mxc,.03)*.42;
          float ao = clamp(gi.a*1.18+.03,0.,1.); vec3 tint = ao/(1.-al*(1.-ao)); c.rgb = c.rgb*mix(tint,vec3(1.),clamp(lum*.22,0.,.45)) + gi.rgb*al*1.15; c.rgb *= 1.-(1.-h.a)*.80*sun/(sun+amb*3.);
        } else c.rgb *= mix(h.a,1.,clamp(lum*.35,0.,.6));
        bool sky = z > uNF.y*.98;
        vec4 f = atmosphere(dir, sky ? 9000. : dist, uEyeY);
        if(sky){ float st = uBlow.x*smoothstep(.55,1.45,uBlow.w); f.a = mix(1.,f.a, max(smoothstep(.16,-.01,dir.y)*.75, st*smoothstep(.85,.10,dir.y)*.95)); if(uBlow.x > 0.) f.a = min(f.a, mix(1., atmosphere(dir,3200.,uEyeY).a, min(1.,uBlow.x*4.)*smoothstep(.95,.22,dir.y)*.94)); }
        else if(uBlow.x > 0.) f.a = max(f.a, uBlow.x*(.10+.34*smoothstep(.02,.24,dir.y)));
        c.rgb = c.rgb*f.a + f.rgb*(1.-f.a) + h.rgb; if(uWindOn > .5) c.rgb = c.rgb*(1.-wi.a)+wi.rgb;
        gl_FragColor = c;
      }`, { ...cam, ...fog, tScene: { value: null }, tHalf: { value: null }, tGI: { value: null }, tWind: { value: null }, uWindOn: { value: 0 }, uBlow: U.uBlow, uUltra: this.mHalf.uniforms.uUltra, uHeat: U.uHeat, uTime: U.uTime, uSunColor: U.uSunColor, uAmbient: U.uAmbient, uPxH: { value: new THREE.Vector2() }, uEyeY: { value: 0 } });

    this.mMotion = pass(/* glsl */`
      varying vec2 vUv; ${DEPTH} uniform sampler2D tIn, tScene; uniform mat4 uPrev, uCarPrev; uniform float uShutter, uN, uMax, uCarBlur; uniform vec2 uPx;
      void main(){
        float z = viewZ(vUv); vec3 P = viewPos(vUv,z); vec4 W = uInvView*vec4(P,1.);
        bool car = textureLod(tScene,vUv,0.).a < .03;
        vec4 q = (car ? uCarPrev : uPrev)*W; vec2 v = (vUv-(q.xy/q.w*.5+.5))*uShutter*(car ? uCarBlur : 1.);
        float l = length(v/uPx); v *= min(1., uMax/max(l,1e-3));
        vec3 c = textureLod(tIn,vUv,0.).rgb;
        if(l < .7){ gl_FragColor = vec4(c,1.); return; }
        float n = fract(52.9829189*fract(dot(gl_FragCoord.xy,vec2(.06711056,.00583715))));
        vec3 s = c; float w = 1.;
        for(int i=0;i<24;i++){ if(float(i) >= uN) break; vec2 uv = vUv + v*((float(i)+n)/uN-.5); 
          bool k2 = textureLod(tScene,uv,0.).a < .03; float k = k2==car ? 1. : 0.;
          if(!car && viewZ(uv) < z*.6-1.) k *= .3;
          s += textureLod(tIn,uv,0.).rgb*k; w += k; }
        gl_FragColor = vec4(s/w,1.);
      }`, { ...cam, tIn: { value: null }, tScene: { value: null }, uPrev: { value: this.prevVP }, uCarPrev: { value: new THREE.Matrix4() }, uCarBlur: { value: 1 }, uShutter: { value: 0.5 }, uN: { value: 9 }, uMax: { value: 46 }, uPx: { value: new THREE.Vector2() } });

    this.mDown = pass(/* glsl */`
      varying vec2 vUv; uniform sampler2D tIn; uniform vec2 uPx; uniform float uFirst;
      vec3 t(vec2 o){ vec3 c = min(textureLod(tIn,vUv+o*uPx,0.).rgb, vec3(60.)); if(uFirst>.5){ float l = max(c.r,max(c.g,c.b)); c *= smoothstep(.7,2.2,l)*.9+.04; c /= 1.+max(c.r,max(c.g,c.b))*.12; } return c; }
      void main(){ vec3 c = t(vec2(0))*.125;
        c += (t(vec2(-1,-1))+t(vec2(1,-1))+t(vec2(-1,1))+t(vec2(1,1)))*.125;
        c += (t(vec2(-2,0))+t(vec2(2,0))+t(vec2(0,-2))+t(vec2(0,2)))*.0625;
        c += (t(vec2(-2,-2))+t(vec2(2,-2))+t(vec2(-2,2))+t(vec2(2,2)))*.03125; gl_FragColor = vec4(c,1.); }`, { tIn: { value: null }, uPx: { value: new THREE.Vector2() }, uFirst: { value: 0 } });
    this.mUp = pass(/* glsl */`
      varying vec2 vUv; uniform sampler2D tIn; uniform vec2 uPx; uniform float uGain;
      void main(){ vec3 c = vec3(0.); for(int j=-1;j<=1;j++) for(int i=-1;i<=1;i++) c += textureLod(tIn,vUv+vec2(i,j)*uPx,0.).rgb*(i==0?2.:1.)*(j==0?2.:1.); gl_FragColor = vec4(c/16.*uGain,1.); }`,
    { tIn: { value: null }, uPx: { value: new THREE.Vector2() }, uGain: { value: 0.8 } }, { blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneFactor, transparent: true });

    this.mLum = pass(/* glsl */`
      uniform sampler2D tIn, tPrev; uniform highp sampler2D tDepth; uniform float uRate, uRate2, uAsp, uDt; uniform vec4 uSunS, uZone; ${LAMP_FS}
      void main(){ float s = 0., w = 0.; for(int j=0;j<12;j++) for(int i=0;i<16;i++){ vec2 uv = mix(uZone.xy,uZone.zw,(vec2(i,j)+.5)/vec2(16.,12.)); float k = 1.-.6*length(uv-vec2(.5,.45)); s += log(max(dot(textureLod(tIn,uv,0.).rgb,vec3(.3,.59,.11)),.01))*k; w += k; }
        float l = s/w, p = textureLod(tPrev,vec2(.5),0.).r; 
        float v = 0.; if(uSunS.w > .001){ for(int i=0;i<24;i++){ float a = float(i)*2.39996, r = .014*sqrt((float(i)+.5)/24.); v += step(.99999,textureLod(tDepth,clamp(uSunS.xy+vec2(cos(a)*uAsp,sin(a))*r,.001,.999),0.).r); } v /= 24.; } v = mix(textureLod(tPrev,vec2(.5),0.).g,v,uRate2);
        float z0 = uRate>=1. ? 0. : textureLod(tPrev,vec2(.5),0.).b, z1 = min(1.,vE*.62); z0 = mix(z0,z1,1.-exp(-uDt*(z1>z0 ? 16. : 1.15)));      // dazzled at once, slow to recover
        gl_FragColor = vec4(uRate>=1. ? l : mix(p,l,uRate),v,z0,1.); }`, { ...lampU, uZone: { value: new THREE.Vector4(0, 0, 1, 1) }, uNF: this.camU.uNF, uDt: { value: 0 }, tDepth: cam.tDepth, uRate2: { value: 1 }, uAsp: { value: 1 }, uSunS: { value: new THREE.Vector4() }, tIn: { value: null }, tPrev: { value: null }, uRate: { value: 1 } }, { vertexShader: LAMP_VS });

    this.mGrade = pass(/* glsl */`
      varying vec2 vUv; uniform sampler2D tIn, tBloom, tFlare, tLum, tLens; uniform float uFlare; uniform vec4 uSunS; ${LAMP_FS}
      float gH(vec2 p){ vec3 q = fract(vec3(p.xyx)*.1031); q += dot(q,q.yzx+33.33); return fract((q.x+q.y)*q.z); }
      float gN(vec2 p){ vec2 i = floor(p), f = fract(p); f = f*f*(3.-2.*f); return mix(mix(gH(i),gH(i+vec2(1,0)),f.x),mix(gH(i+vec2(0,1)),gH(i+vec2(1,1)),f.x),f.y); } uniform float uExposure, uBloom, uLens, uTime, uFade, uSatur; uniform vec2 uPx, uEv; uniform vec3 uFlash, uAmbient, uSunColor, uLensC; uniform vec4 uBlade;
      // ACES filmic fit (Stephen Hill)
      vec3 aces(vec3 c){ c = mat3(.59719,.07600,.02840,.35458,.90834,.13383,.04823,.01566,.83777)*c;
        c = (c*(c+.0245786)-.000090537)/(c*(.983729*c+.4329510)+.238081);
        return clamp(mat3(1.60475,-.10208,-.00327,-.53108,1.10813,-.07276,-.07367,-.00605,1.07602)*c,0.,1.); }
      void main(){
        vec2 uv = vUv, d = uv-.5; float r2 = dot(d,d);
        vec4 lens = textureLod(tLens,uv,0.); uv += lens.xy*.085;            // water on the glass bends the picture
        // A trace of colour fringing towards the corners.
        vec2 ca = d*r2*.0055;
        vec3 c = vec3(textureLod(tIn,uv+ca,0.).r, textureLod(tIn,uv,0.).g, textureLod(tIn,uv-ca,0.).b);
        vec3 b = textureLod(tBloom,uv,0.).rgb;
        float wetG = min(1.,length(lens.xy)*3.); c = c + b*uBloom*(1.+wetG*1.2);
        // The sun straight into the lens: a few pale ghosts of it across the picture, and a soft ring.
        if(uFlare > 0.){ vec2 g = 1.-vUv, v = (.5-g)*.42; vec3 fl = vec3(0.); for(int i=0;i<5;i++){ float fi = float(i); vec2 o = g+v*fi; float k = pow(max(1.-length(.5-o)*1.55,0.),2.5); fl += max(textureLod(tFlare,o,0.).rgb-.35,0.)*k*mix(vec3(1.,.62,.32),vec3(.38,.68,1.),fi*.25)*(i == 2 ? .3 : 1.); }
          vec2 hv = normalize(v+1e-5)*.46; fl += max(textureLod(tFlare,g+hv,0.).rgb-.35,0.)*pow(max(1.-abs(length(.5-g)-.38)*5.,0.),2.)*vec3(.55,.75,1.)*.6; c += fl*uFlare*(1.+wetG); }
        // Glare: a star of light round the sun, a streak, a soft ring, and the dust on the glass lighting up.
        { float vis = textureLod(tLum,vec2(.5),0.).g*uSunS.w; if(vis > .003){
          vec2 asp = vec2(uPx.y/uPx.x,1.), q = (vUv-uSunS.xy)*asp; float r = length(q), an = atan(q.y,q.x), base = clamp(exp(textureLod(tLum,vec2(.5),0.).r),.05,1.2); vec3 S = uSunColor/max(max(uSunColor.r,uSunColor.g),.01), G = S*(.20*exp(-r*2.1)+.85*exp(-r*11.));
          float len = max(.6+.4*sin(an*3.+1.)+.25*sin(an*11.),.12), ray = pow(abs(cos(an*3.+.42)),220.)*1.1+pow(abs(cos(an*3.+.42+1.571)),420.)*.35; ray += pow(gN(vec2(an*31.,4.)),7.)*1.1*exp(-r*6.); G += S*ray*exp(-r*4.6/len)*smoothstep(.0,.02,r)*1.05;
          G += vec3(.45,.68,1.)*exp(-abs(q.y)*230.)*exp(-abs(q.x)*2.4)*.40+S*exp(-abs(q.y)*70.)*exp(-abs(q.x)*4.5)*.12;
          float ring = exp(-pow((r-.40)*30.,2.)); G += ring*.055*(.6+.6*cos(6.283*((r-.36)*9.+vec3(0.,.33,.67))));
          vec2 ax = (.5-uSunS.xy)*asp, pc = (vUv-.5)*asp; float edge = .0; for(int i=0;i<6;i++){ float fi = float(i), k = fi < 1. ? .35 : fi < 2. ? .62 : fi < 3. ? 1.05 : fi < 4. ? 1.38 : fi < 5. ? 1.75 : -.42, R = fi < 1. ? .030 : fi < 2. ? .075 : fi < 3. ? .022 : fi < 4. ? .13 : fi < 5. ? .052 : .19; vec2 e = pc-ax*k; float d1 = length(e), hex = max(abs(e.x)*.866+abs(e.y)*.5,abs(e.y)); d1 = mix(d1,hex,.6); G += smoothstep(R,R*.90,d1)*(.35+.65*smoothstep(R*.2,R,d1))*(i == 3 || i == 5 ? .018 : .045)*mix(vec3(1.,.72,.42),vec3(.42,.78,1.),fract(fi*.37+.1)); }
          vec2 dc = floor(vUv*asp*46.), df = fract(vUv*asp*46.)-.5, dh = vec2(gH(dc),gH(dc+7.3)); float speck = smoothstep(.30,.05,length(df-(dh-.5)*.6)/(.35+dh.x))*step(.80,gH(dc+3.1)), smear = smoothstep(.45,.85,gN(vUv*asp*vec2(3.,9.)+gN(vUv*asp*5.)*2.)); G += S*(speck*.40+smear*.10)*exp(-r*2.6);
          c += G*vis*base*1.25*(1.+wetG*.6); } }
        // Headlamps straight into the lens: a burning core and a star on each, one long streak, ghosts, and a veil over everything.
        if(vE > .003){ vec2 asp = vec2(uPx.y/uPx.x,1.); vec3 H = vec3(0.); vec4 VL[8]; VL[0] = vL0; VL[1] = vL1; VL[2] = vL2; VL[3] = vL3; VL[4] = vL4; VL[5] = vL5; VL[6] = vL6; VL[7] = vL7; for(int i=0;i<8;i++){ float e = VL[i].w; if(e < .002) continue; vec2 q = (vUv-VL[i].xy)*asp; float r = length(q), an = atan(q.y,q.x); if(r > 1.4) continue; float s = pow(abs(cos(an*3.+.42)),160.)+.35*pow(abs(cos(an*3.+1.99)),300.)+.30*pow(abs(cos(an*7.+1.1)),40.)*exp(-r*22.);
            H += e*(uLampC*(.0011/(r*r+.0009)+s*.55*exp(-r*(9./(.5+min(e,1.5))))*smoothstep(.0,.012,r)+.085*exp(-r*3.4))+vec3(.42,.66,1.)*exp(-abs(q.y)*300.)*exp(-abs(q.x)*2.1)*.34); }
          vec2 ax = (.5-uLampM.xy)*asp, pc = (vUv-.5)*asp; for(int i=0;i<6;i++){ float fi = float(i), k = fi < 1. ? .30 : fi < 2. ? .58 : fi < 3. ? .95 : fi < 4. ? 1.30 : fi < 5. ? 1.7 : -.5, R = fi < 1. ? .024 : fi < 2. ? .062 : fi < 3. ? .018 : fi < 4. ? .115 : fi < 5. ? .045 : .16; vec2 q = pc-ax*k; float d1 = mix(length(q),max(abs(q.x)*.866+abs(q.y)*.5,abs(q.y)),.6); H += min(vE,2.5)*smoothstep(R,R*.90,d1)*(.3+.7*smoothstep(R*.2,R,d1))*(i == 3 || i == 5 ? .010 : .026)*mix(vec3(1.,.80,.5),vec3(.42,.78,1.),fract(fi*.37+.1)); }
          float rl = length((vUv-uLampM.xy)*asp); vec2 dc = floor(vUv*asp*46.), df = fract(vUv*asp*46.)-.5, dh = vec2(gH(dc),gH(dc+7.3)); float speck = smoothstep(.30,.05,length(df-(dh-.5)*.6)/(.35+dh.x))*step(.80,gH(dc+3.1)), smear = smoothstep(.45,.85,gN(vUv*asp*vec2(3.,9.)+gN(vUv*asp*5.)*2.)); H += uLampC*min(vE,2.5)*(speck*.13+smear*.05)*exp(-rl*2.4)+uLampC*min(vE*vE,6.)*.032;
          c += H*1.25*(1.+wetG*.8); }
        // Mud on it blocks the view and catches the light; what a wiper leaves only veils it.
        { vec3 li = uAmbient*.85+uSunColor*.10, T = exp(-lens.z*vec3(2.2,2.8,3.6)); c = c*T + uLensC*li*(.72+2.2*clamp(lens.x*.5-lens.y,-.25,.6))*(1.-T); c = mix(c, c*.82+uLensC*li*.30, clamp(lens.w,0.,.6)); }
        if(uBlade.y > .5){ vec2 q = vec2((vUv.x-.5)*uPx.y/uPx.x, vUv.y-uBlade.z), a = vec2(sin(uBlade.x),cos(uBlade.x)); float al = dot(q,a), ac = dot(q,vec2(a.y,-a.x)), rub = smoothstep(.0125,.0065,abs(ac))*smoothstep(uBlade.w+.01,uBlade.w-.004,al)*smoothstep(.24,.26,al), arm = smoothstep(.024,.014,abs(ac-.016)+max(al-.35,0.)*.012)*smoothstep(.80,.79,al);
          c = mix(c, (uAmbient*.05+uSunColor*.004)*(1.+2.*smoothstep(.004,.0,abs(ac+.004))), max(rub,arm*.97)); }
        float l = exp(textureLod(tLum,vec2(.5),0.).r);
        float ev = clamp(pow(.20/max(l,.02),l > .20 ? .70 : .55), uEv.x, uEv.y)*(1.-.60*textureLod(tLum,vec2(.5),0.).b);
        c *= uExposure*ev; c += uFlash;
        c *= 1.-r2*.62;
        c = aces(c*1.05);
        c = pow(c, vec3(1./2.2));
        // Grade: warm highlights, slightly cool shadows, gentle contrast.
        float g = dot(c,vec3(.3,.59,.11));
        { float M = max(c.r,max(c.g,c.b)), S = (M-min(c.r,min(c.g,c.b)))/max(M,.001); c = mix(vec3(g),c,uSatur*(1.-.30*smoothstep(.40,.85,S)*smoothstep(.35,.80,M))); }   // colours that are both strong and bright ease off
        c += mix(vec3(-.006,.0,.012), vec3(.016,.004,-.016), smoothstep(.15,.8,g));
        c = mix(c, c*c*(3.-2.*c), .22);
        gl_FragColor = vec4(c*uFade, 1.);
      }`, { ...lampU, uNF: this.camU.uNF, tDepth: this.camU.tDepth, uAsp: this.mLum.uniforms.uAsp, tIn: { value: null }, tBloom: { value: null }, tLum: { value: null }, tLens: { value: null }, tFlare: { value: null }, uFlare: { value: quality.ultra ? 0.055 : quality.reflect ? 0.035 : 0 }, uSunS: this.mLum.uniforms.uSunS, uAmbient: U.uAmbient, uSunColor: U.uSunColor, uLensC: { value: new THREE.Color(0.15, 0.098, 0.055) }, uBlade: { value: new THREE.Vector4(0, 0, 0, 0) }, uExposure: { value: 1 }, uEv: { value: new THREE.Vector2(0.62, 2.3) }, uBloom: { value: 0.075 }, uLens: { value: 0 }, uTime: U.uTime, uFade: { value: 1 }, uSatur: { value: 1.06 }, uPx: { value: new THREE.Vector2() }, uFlash: { value: new THREE.Color(0, 0, 0) } }, { vertexShader: LAMP_VS });

    this.mAA = pass(/* glsl */`
      varying vec2 vUv; uniform sampler2D tIn; uniform vec2 uPx; uniform float uTime, uSharp;
      float L(vec3 c){ return dot(c,vec3(.299,.587,.114)); }
      void main(){
        vec3 m = textureLod(tIn,vUv,0.).rgb; vec3 n=textureLod(tIn,vUv+vec2(0,uPx.y),0.).rgb,s=textureLod(tIn,vUv-vec2(0,uPx.y),0.).rgb,e=textureLod(tIn,vUv+vec2(uPx.x,0),0.).rgb,w=textureLod(tIn,vUv-vec2(uPx.x,0),0.).rgb;
        float lm=L(m),ln=L(n),ls=L(s),le=L(e),lw=L(w), mn=min(lm,min(min(ln,ls),min(le,lw))), mx=max(lm,max(max(ln,ls),max(le,lw)));
        vec3 c = m;
        if(mx-mn > max(.045,mx*.12)){
          float nw=L(textureLod(tIn,vUv+vec2(-uPx.x,uPx.y),0.).rgb),ne=L(textureLod(tIn,vUv+uPx,0.).rgb),sw=L(textureLod(tIn,vUv-uPx,0.).rgb),se=L(textureLod(tIn,vUv+vec2(uPx.x,-uPx.y),0.).rgb);
          vec2 d = vec2(-((nw+ne)-(sw+se)), ((nw+sw)-(ne+se)));
          d = clamp(d/(min(abs(d.x),abs(d.y))+max((nw+ne+sw+se)*.03125,.0078)),-6.,6.)*uPx;
          vec3 a = .5*(textureLod(tIn,vUv-d*.1667,0.).rgb+textureLod(tIn,vUv+d*.1667,0.).rgb);
          vec3 b = a*.5+.25*(textureLod(tIn,vUv-d*.5,0.).rgb+textureLod(tIn,vUv+d*.5,0.).rgb);
          float lb=L(b); c = (lb<mn||lb>mx)?a:b;
        } else c = clamp(m+(m*4.-n-s-e-w)*uSharp, min(m,min(min(n,s),min(e,w))), max(m,max(max(n,s),max(e,w))));
        float g = fract(sin(dot(gl_FragCoord.xy+fract(uTime)*61.7,vec2(12.9898,78.233)))*43758.5453)-.5;
        c += g*.022*(1.-.55*L(c));
        gl_FragColor = vec4(c,1.);
      }`, { tIn: { value: null }, uPx: { value: new THREE.Vector2() }, uTime: U.uTime, uSharp: { value: 0.16 } });

    // Many slightly different pictures of one moment, averaged: clean edges, true motion blur, smooth light.
    this.mAcc = pass('varying vec2 vUv; uniform sampler2D tIn; uniform float uK; void main(){ gl_FragColor = vec4(pow(max(textureLod(tIn,vUv,0.).rgb,0.),vec3(2.2)),uK); }', { tIn: { value: null }, uK: { value: 1 } }, { transparent: true, blending: THREE.CustomBlending, blendSrc: THREE.SrcAlphaFactor, blendDst: THREE.OneMinusSrcAlphaFactor });
    this.mShow = pass(`varying vec2 vUv; uniform sampler2D tIn; uniform vec2 uPx; uniform float uTime, uSharp, uGrain; vec3 T(vec2 o){ return pow(max(textureLod(tIn,vUv+o*uPx,0.).rgb,0.),vec3(1./2.2)); }
      void main(){ vec3 m = T(vec2(0.)), n = T(vec2(0.,1.)), s = T(vec2(0.,-1.)), e = T(vec2(1.,0.)), w = T(vec2(-1.,0.)); vec3 c = clamp(m+(m*4.-n-s-e-w)*uSharp, min(m,min(min(n,s),min(e,w))), max(m,max(max(n,s),max(e,w))));
        float g = fract(sin(dot(gl_FragCoord.xy+fract(uTime)*61.7,vec2(12.9898,78.233)))*43758.5453)-.5; gl_FragColor = vec4(c+g*uGrain*(1.-.55*dot(c,vec3(.3,.59,.11))),1.); }`, { tIn: { value: null }, uPx: { value: new THREE.Vector2() }, uTime: U.uTime, uSharp: { value: 0.2 }, uGrain: { value: 0.012 } });

    this.lumA = new THREE.WebGLRenderTarget(1, 1, { ...HALF, minFilter: THREE.NearestFilter, magFilter: THREE.NearestFilter }); this.lumB = this.lumA.clone();
    const blank = new THREE.DataTexture(new Uint8Array([0, 0, 0, 0]), 1, 1); blank.needsUpdate = true; this.blank = blank;
    this.mGrade.uniforms.tLens.value = blank;
    this.first = true; this.frame = 0;
    this.mirror = new THREE.PerspectiveCamera(); this.mirror.layers.set(0);
  }

  setSize(w, h) {
    this.w = w; this.h = h;
    const W = Math.max(320, Math.round(w * this.scale)), H = Math.max(180, Math.round(h * this.scale));
    if (W === this.W && H === this.H) return;
    this.W = W; this.H = H;
    for (const k of ['scene', 'hdr', 'hdr2', 'ldr', 'halfA', 'halfB', 'gi', 'wind', 'refl', 'acc']) if (this[k]) { this[k].depthTexture?.dispose(); this[k].dispose(); }
    (this.bloom || []).forEach((t) => t.dispose());
    const dt = new THREE.DepthTexture(W, H, THREE.UnsignedIntType);
    this.scene = new THREE.WebGLRenderTarget(W, H, { ...HALF, depthBuffer: true, samples: this.q.msaa, depthTexture: dt });
    this.hdr = new THREE.WebGLRenderTarget(W, H, HALF); this.hdr2 = new THREE.WebGLRenderTarget(W, H, HALF);
    this.ldr = new THREE.WebGLRenderTarget(W, H, { depthBuffer: false, minFilter: THREE.LinearFilter, magFilter: THREE.LinearFilter });
    const w2 = W >> 1, h2 = H >> 1;
    this.halfA = new THREE.WebGLRenderTarget(w2, h2, HALF); this.halfB = new THREE.WebGLRenderTarget(w2, h2, HALF); this.wind = new THREE.WebGLRenderTarget(w2, h2, HALF); if (this.q.ultra) this.gi = new THREE.WebGLRenderTarget(w2, h2, HALF);
    this.refl = new THREE.WebGLRenderTarget(w2, h2, { ...HALF, depthBuffer: true, generateMipmaps: true, minFilter: THREE.LinearMipmapLinearFilter, wrapS: THREE.MirroredRepeatWrapping, wrapT: THREE.MirroredRepeatWrapping });
    this.bloom = []; let bw = w2, bh = h2;
    for (let i = 0; i < 6 && bh > 8; i++) { this.bloom.push(new THREE.WebGLRenderTarget(bw, bh, HALF)); bw >>= 1; bh >>= 1; }
    this.camU.tDepth.value = dt; this.acc = null;
    U.uResolution.value.set(W, H);
    this.mHalf.uniforms.uPx.value.set(1 / w2, 1 / h2); this.mComp.uniforms.uPxH.value.set(1 / w2, 1 / h2);
    this.mMotion.uniforms.uPx.value.set(1 / W, 1 / H); this.mDof.uniforms.uPx.value.set(1 / W, 1 / H); this.mGrade.uniforms.uPx.value.set(1 / W, 1 / H); this.mAA.uniforms.uPx.value.set(1 / W, 1 / H);
    this.first = true;
  }

  _draw(mat, target, clear = false) {
    this.quad.material = mat; this.r.setRenderTarget(target); if (clear) this.r.clear(); this.r.render(this.qs, this.qc);
  }

  /** Mirror the scene in a horizontal plane for puddles and wet mud. */
  reflect(scene, cam, planeY) {
    const m = this.mirror, C = new THREE.Vector3().setFromMatrixPosition(cam.matrixWorld); U.uReflY.value = planeY;
    if (C.y - planeY < 0.03) { U.uReflectOn.value = 0; return; }
    const R = new THREE.Matrix4().set(1, 0, 0, 0, 0, -1, 0, 2 * planeY, 0, 0, 1, 0, 0, 0, 0, 1);
    // Reflect the camera, then flip its own X so triangles keep their winding.
    m.matrixAutoUpdate = false; m.matrixWorldAutoUpdate = false;
    m.matrixWorld.multiplyMatrices(R, cam.matrixWorld).multiply(new THREE.Matrix4().makeScale(-1, 1, 1));
    m.matrixWorldInverse.copy(m.matrixWorld).invert();
    m.projectionMatrix.copy(cam.projectionMatrix);
    // Oblique near plane: nothing below the water shows up in it.
    const pl = new THREE.Plane(new THREE.Vector3(0, 1, 0), -planeY - 0.02).applyMatrix4(m.matrixWorldInverse);
    const cp = new THREE.Vector4(pl.normal.x, pl.normal.y, pl.normal.z, pl.constant), e = m.projectionMatrix.elements;
    const q = new THREE.Vector4((Math.sign(cp.x) + e[8]) / e[0], (Math.sign(cp.y) + e[9]) / e[5], -1, (1 + e[10]) / e[14]);
    cp.multiplyScalar(2 / cp.dot(q)); e[2] = cp.x; e[6] = cp.y; e[10] = cp.z + 1; e[14] = cp.w;
    m.projectionMatrixInverse.copy(m.projectionMatrix).invert();
    U.uReflMat.value.set(0.5, 0, 0, 0.5, 0, 0.5, 0, 0.5, 0, 0, 0.5, 0.5, 0, 0, 0, 1).multiply(m.projectionMatrix).multiply(m.matrixWorldInverse);
    U.uReflectOn.value = 0; U.tReflect.value = null;
    const sm = this.r.shadowMap; sm.autoUpdate = false; this.r.setRenderTarget(this.refl); this.r.clear(); this.r.render(scene, m); sm.autoUpdate = true;     // the main view draws the shadow maps
    U.tReflect.value = this.refl.texture; U.uReflectOn.value = 1;
  }

  /** Build every pass now, so that none is built in the middle of a drive. */
  async warm() { const c = new THREE.Scene(); for (const k in this) if (/^m[A-Z]/.test(k) && this[k].isShaderMaterial && (this.q.ultra || (k !== 'mGI' && k !== 'mDof'))) { const q = new THREE.Mesh(TRI, this[k]); q.frustumCulled = false; c.add(q); } await this.r.compileAsync(c, this.qc); }

  /** accum: { i } the i-th picture of one moment to average; still: nothing moves; hide: do not show it yet. */
  render({ scene, camera, fx, shadows, head, dt, carMatrix, carMatrixPrev, planeY, overlay, focus, accum, inside }) {
    if (inside) this.tailC.value.setRGB(0, 0, 0); else this.tailC.value.copy(U.uTailC.value);      // their glow in the mist is behind us, not in the cabin
    const r = this.r, cu = this.camU; this.frame++;
    r.autoClear = false; r.setClearColor(0x000000, 1);
    scene.updateMatrixWorld(); camera.updateMatrixWorld();
    // Shadows once, before anything that uses them.
    r.shadowMap.autoUpdate = false; r.shadowMap.needsUpdate = true;
    if (planeY !== null && this.q.reflect) this.reflect(scene, camera, planeY); else { U.uReflectOn.value = 0; U.tReflect.value = this.refl.texture; }
    U.uRelief.value = this.q.sim === 'low' ? 0 : 1; U.uPZ.value.set(camera.projectionMatrix.elements[10], camera.projectionMatrix.elements[14]);
    r.setRenderTarget(this.scene); r.clear(); r.render(scene, camera); U.uRelief.value = 0;

    cu.uInvProj.value.copy(camera.projectionMatrixInverse); cu.uInvView.value.copy(camera.matrixWorld); cu.uNF.value.set(camera.near, camera.far);
    const hu = this.mHalf.uniforms; hu.uProj.value.copy(camera.projectionMatrix); hu.uFrame.value = this.frame; hu.uEyeY.value = U.uOrigin.value.y;
    shadows.lights.forEach((l, i) => { hu['tS' + i].value = l.shadow.map ? l.shadow.map.depthTexture : null; hu.uSM.value[i].copy(l.shadow.matrix); });
    if (head && head.visible) { const m = head.castShadow && head.shadow.map; hu.tHS.value = m ? head.shadow.map.depthTexture : hu.tS0.value; hu.uHSM.value.copy(head.shadow.matrix); hu.uHeadS.value = m ? 1 : 0; } else { hu.uHeadS.value = 0; hu.tHS.value = hu.tS0.value; }
    if (shadows.lights[2].shadow.map) {
      this._draw(this.mHalf, this.halfA);
      const b = this.mBlur.uniforms;
      b.tIn.value = this.halfA.texture; b.uDir.value.set(1 / this.halfA.width, 0); this._draw(this.mBlur, this.halfB);
      b.tIn.value = this.halfB.texture; b.uDir.value.set(0, 1 / this.halfA.height); this._draw(this.mBlur, this.halfA);
      const blow = (U.uBlow.value.z > 0.015 || U.uMist.value.x > 0.02) && this.q.sim !== 'low'; this.mWind.uniforms.uN.value = this.fine ? 26 : this.q.ultra ? 14 : this.q.sim === 'high' ? 10 : 6; this.mComp.uniforms.uWindOn.value = blow ? 1 : 0; this.mComp.uniforms.tWind.value = this.wind.texture;
      if (blow) { this._draw(this.mWind, this.wind); b.tIn.value = this.wind.texture; b.uDir.value.set(1 / this.halfA.width, 0); this._draw(this.mBlur, this.halfB); b.tIn.value = this.halfB.texture; b.uDir.value.set(0, 1 / this.halfA.height); this._draw(this.mBlur, this.wind); }
      if (this.mGI && this.q.ultra) { this.mGI.uniforms.tScene.value = this.scene.texture; this._draw(this.mGI, this.gi); for (const k of [1, 1.8]) { b.tIn.value = this.gi.texture; b.uDir.value.set(k / this.halfA.width, 0); this._draw(this.mBlur, this.halfB); b.tIn.value = this.halfB.texture; b.uDir.value.set(0, k / this.halfA.height); this._draw(this.mBlur, this.gi); } }
    }
    const c = this.mComp.uniforms; c.tScene.value = this.scene.texture; c.tHalf.value = this.halfA.texture; hu.uUltra.value = this.q.ultra ? 1 : 0; c.tGI.value = this.gi ? this.gi.texture : this.halfA.texture; c.uEyeY.value = camera.matrixWorld.elements[13] + U.uOrigin.value.y;
    this._draw(this.mComp, this.hdr);
    // From inside the car, dust and rain begin on the far side of the glass.
    if (fx) { let was = 0; if (inside) { was = camera.near; camera.near = inside.clear; camera.updateProjectionMatrix(); } r.setRenderTarget(this.hdr); r.render(fx, camera); if (inside) { camera.near = was; camera.updateProjectionMatrix(); } }

    // Motion blur relative to a 1/48 s shutter, whatever the frame rate.
    this.vp.multiplyMatrices(camera.projectionMatrix, camera.matrixWorldInverse);
    if (this.first) this.prevVP.copy(this.vp);
    const mu = this.mMotion.uniforms; let src = this.hdr;
    if (focus && this.q.ultra) { const du = this.mDof.uniforms; du.tIn.value = this.hdr.texture; du.uFocus.value = focus.z; du.uAper.value = focus.k * this.H / 1000; du.uN.value = this.fine ? 96 : 40; du.uBlades.value = focus.blades || 0; du.uSq.value = focus.sq || 1; this._draw(this.mDof, this.hdr2); src = this.hdr2; }
    if (this.q.motion && !this.first && !(accum && accum.still)) {
      mu.tIn.value = src.texture; mu.tScene.value = this.scene.texture; mu.uN.value = this.fine ? 22 : 9; mu.uMax.value = this.fine ? this.H * 0.055 : Math.max(46, this.H * 0.032); mu.uShutter.value = Math.min(1.6, (this.q.motion / 60) / Math.max(dt, 1 / 240));
      mu.uCarBlur.value = inside ? 0.22 : 1;      // the eye follows the dash, not the shaking
      if (carMatrix) mu.uCarPrev.value.copy(this.prevVP).multiply(carMatrixPrev).multiply(new THREE.Matrix4().copy(carMatrix).invert());
      const to = src === this.hdr ? this.hdr2 : this.hdr; this._draw(this.mMotion, to); src = to;
    }
    if (inside) src = inside.glass.apply(src, src === this.hdr ? this.hdr2 : this.hdr, camera, inside.sim);
    // Bloom
    const d = this.mDown.uniforms, B = this.bloom; let s = src;
    for (let i = 0; i < B.length; i++) { d.tIn.value = s.texture; d.uPx.value.set(1 / s.width, 1 / s.height); d.uFirst.value = i === 0 ? 1 : 0; this._draw(this.mDown, B[i]); s = B[i]; }
    const u = this.mUp.uniforms;
    for (let i = B.length - 1; i > 0; i--) { u.tIn.value = B[i].texture; u.uPx.value.set(1 / B[i].width, 1 / B[i].height); this._draw(this.mUp, B[i - 1]); }
    // Eye adaptation
    this.mLum.uniforms.uZone.value.set(...(inside ? [0.16, 0.44, 0.86, 0.86] : [0, 0, 1, 1]));      // indoors, expose for what is outside
    const l = this.mLum.uniforms, S = this._sun || (this._sun = new THREE.Vector4()); S.set(U.uSunDir.value.x, U.uSunDir.value.y, U.uSunDir.value.z, 0).applyMatrix4(this.vp); l.uAsp.value = this.H / this.W; l.uRate2.value = this.first ? 1 : 1 - Math.exp(-dt * 14);
    if (S.w > 0 && this.glare > 0) { const sx = S.x / S.w * 0.5 + 0.5, sy = S.y / S.w * 0.5 + 0.5, out = Math.max(0, -sx, sx - 1, -sy, sy - 1); l.uSunS.value.set(sx, sy, 0, this.glare * Math.max(0, 1 - out / 0.22) ** 2); } else l.uSunS.value.w = 0;
    l.tIn.value = src.texture; l.tPrev.value = this.lumA.texture; l.uDt.value = dt; l.uRate.value = this.first ? 1 : 1 - Math.exp(-dt * 1.6); this._draw(this.mLum, this.lumB);
    [this.lumA, this.lumB] = [this.lumB, this.lumA];
    const g = this.mGrade.uniforms; g.tIn.value = src.texture; g.tBloom.value = B[0].texture; g.tFlare.value = B[Math.min(2, B.length - 1)].texture; g.tLum.value = this.lumA.texture; g.tLens.value = overlay || this.blank;
    this._draw(this.mGrade, this.ldr);
    if (accum) {
      if (!this.acc) this.acc = new THREE.WebGLRenderTarget(this.W, this.H, { ...HALF, type: r.extensions.has('EXT_float_blend') && r.extensions.has('EXT_color_buffer_float') ? THREE.FloatType : THREE.HalfFloatType, minFilter: THREE.LinearFilter, magFilter: THREE.LinearFilter }); r.extensions.has('OES_texture_float_linear');
      const a = this.mAcc.uniforms, s = this.mShow.uniforms; a.tIn.value = this.ldr.texture; a.uK.value = 1 / (accum.i + 1); this._draw(this.mAcc, this.acc); if (!accum.hide) { s.tIn.value = this.acc.texture; s.uPx.value.set(1 / this.W, 1 / this.H); this._draw(this.mShow, null); }
    } else { this.mAA.uniforms.tIn.value = this.ldr.texture; this._draw(this.mAA, null); }
    this.prevVP.copy(this.vp); this.first = false;
  }
}
