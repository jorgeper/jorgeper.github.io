// Spray: water once it has torn itself to pieces. The tyres and the nose of the car only say "this much, from here, this way";
// each of those shots is a row in a small texture, and the graphics card makes a handful of drops of every row, flies them,
// and lets them burst where they land. Big drops carry far, small ones are stopped by the air: that alone gives a splash its shape.
import * as THREE from 'three';
import { U, FOG, LAMPS, NOISE } from '../render/shared.js';

export const FROM = { WING: 0, NOSE: 1, CROWN: 2, TREAD: 3 };
const ROWS = 2048, TX = 5, LIFE = 2.3;

export class Spray {
  /** drops: how many to make of every shot, by how fast this computer is. */
  constructor(pipe, scene, drops = 48) {
    const DROPS = this.drops = drops; this.now = 0; this.head = 0; this.n = 0; this.serial = 1; this.D = new Float32Array(ROWS * TX * 4); for (let i = 0; i < ROWS; i++) this.D[i * TX * 4 + 3] = -99;
    this.tex = new THREE.DataTexture(this.D, TX, ROWS, THREE.RGBAFormat, THREE.FloatType); this.tex.needsUpdate = true;
    const g = this.g = new THREE.InstancedBufferGeometry(), q = new THREE.PlaneGeometry(2, 2); g.setAttribute('position', q.attributes.position); g.setIndex(q.index); g.instanceCount = 0;
    this.u = { tRow: { value: this.tex }, uHead: { value: 0 }, uNow: { value: 0 }, uTall: { value: 1 }, uSunColor: U.uSunColor, uAmbient: U.uAmbient, uCarPos: U.uCarPos, uWind: U.uWind, uEyeY: { value: 0 }, uRes: U.uResolution, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: U.uTailC, tS1: { value: null }, uSM1: { value: new THREE.Matrix4() }, ...pipe.camU, ...pipe.fogU };
    const m = new THREE.ShaderMaterial({ uniforms: this.u, transparent: true, depthTest: false, depthWrite: false, side: THREE.DoubleSide, blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneMinusSrcAlphaFactor,
      vertexShader: /* glsl */`uniform highp sampler2D tRow; uniform int uHead; uniform float uNow, uTall, uEyeY; uniform vec2 uWind, uRes; uniform vec3 uCarPos, uSunColor, uAmbient; uniform highp sampler2DShadow tS1; uniform mat4 uSM1;
varying vec2 vQ; varying float vZ, vKind; varying vec4 vC; ${NOISE} ${FOG} ${LAMPS}
uvec3 pcg(uvec3 v){ v = v*1664525u+1013904223u; v.x += v.y*v.z; v.y += v.z*v.x; v.z += v.x*v.y; v ^= v>>16u; v.x += v.y*v.z; v.y += v.z*v.x; v.z += v.x*v.y; return v; }
void gone(){ gl_Position = vec4(2.,2.,2.,1.); vQ = vec2(0.); vZ = 0.; vKind = 0.; vC = vec4(0.); }
void main(){
  int e = gl_InstanceID/${DROPS}, j = gl_InstanceID-e*${DROPS}, row = (uHead-e+${ROWS})%${ROWS};
  vec4 a = texelFetch(tRow,ivec2(0,row),0), b = texelFetch(tRow,ivec2(1,row),0), c = texelFetch(tRow,ivec2(2,row),0), d = texelFetch(tRow,ivec2(3,row),0), t = texelFetch(tRow,ivec2(4,row),0);
  uint id = uint(d.w); vec3 h = vec3(pcg(uvec3(uint(j),id,7u)))/4294967295., h2 = vec3(pcg(uvec3(uint(j)+977u,id,31u)))/4294967295.;
  float age = uNow-a.w+h.x*b.z; if(age <= 0. || age > ${LIFE.toFixed(1)}){ gone(); return; }
  vec3 p0 = a.xyz-vec3(b.x,0.,b.y)*h.x, O = vec3(c.x,0.,c.y), F = vec3(c.z,0.,c.w), vel; float v = d.x, k = d.y, mode = d.z, u = t.w-length(b.xy)*h.x, r = h.y;
  // Jets: water leaves in fingers, not as an even fan. They sit still along the road, so the car lays them down one after another.
  vec2 w = vec2(u*1.55+dot(O,vec3(3.1,0.,5.7))*9., r*1.25); float fin = 1.-abs(vnoise(w)*2.-1.), fine = 1.-abs(vnoise(w*vec2(3.3,1.6)+17.)*2.-1.), lump = vnoise(vec2(u*.55+4.,r*2.+9.)), jet = fin*fin*.62+fine*fine*.30+lump*.42;
  if(mode < .5){ float an = mix(.13,1.16,pow(r,.85))+(h.z-.5)*.09, s = (1.2+v*(.53-.16*r)*(.42+.60*k))*(.30+1.0*jet+.16*h2.y); vel = O*cos(an)*s + vec3(0.,sin(an)*s*uTall,0.) + F*v*(.52-.24*r)*(.8+.3*h2.z); p0 += O*.10*h2.x; }
  else if(mode < 1.5){ float x = h.y*2.-1.; vec3 S = vec3(F.z,0.,-F.x); p0 += S*x*.72; float n1 = 1.-abs(vnoise(vec2(x*2.6+3.,u*.35))*2.-1.), n2 = vnoise(vec2(x*7.,u*.9+5.)), s = .22+.85*n1*n1+.35*n2; vel = F*v*(.50+.42*h.z*(.4+.6*n1)) + S*x*(1.6+v*.24)*(.6+.7*h2.y) + vec3(0.,(1.0+v*.27)*k*s*(1.-.35*x*x)*uTall,0.); }
  else if(mode < 2.5){ float q = 6.2831853*h.y; vec3 S = vec3(F.z,0.,-F.x), D = O*cos(q)+S*sin(q); float s = (1.8+v*.34*k)*(.45+.75*(1.-abs(vnoise(vec2(q*2.2,u))*2.-1.))+.2*h.z), an = .75+.45*h2.y; vel = D*cos(an)*s + vec3(0.,sin(an)*s*1.25*uTall,0.) + F*v*.45; p0 += D*.22; }
  else { float th = .12+1.05*h.y*h.y; vel = F*v*(1.-cos(th))*.9 + vec3(0.,sin(th)*v*.34*(.5+.6*h.z),0.) + vec3(F.z,0.,-F.x)*(h2.x-.5)*(1.+v*.07); p0.y += .12*h2.y; p0 += vec3(F.z,0.,-F.x)*(h2.z-.5)*.2; }
  // A few heavy drops, a great many light ones.
  float z5 = h2.x*h2.x; z5 *= z5*h2.x; float rad = mix(.0017,.0098,z5)*(.85+.4*k)*(mode > 2.5 ? .7 : 1.); float kd = clamp(.0034/rad,.30,2.7), g = 9.8;
  float ex = exp(-kd*age), el = (1.-ex)/kd; vec3 p = p0+vel*el; p.y -= g*(age-el)/kd; vec3 V = vel*ex; V.y -= g*(1.-ex)/kd; vec2 blow = uWind*.22*(1.-smoothstep(.002,.005,rad)); p.xz += blow*age*age; vKind = 0.; float since = 0.;
  if(p.y < b.w && V.y < 0.){ // landed: find when, and let the bigger ones kick up a little crown there
    if(rad < .0034 || mode > 2.5){ gone(); return; } float T = age, E1, L1; for(int i=0;i<4;i++){ E1 = exp(-kd*T); L1 = (1.-E1)/kd; float y = p0.y+vel.y*L1-g*(T-L1)/kd-b.w, dy = vel.y*E1-g*L1; if(dy > -.2) break; T = clamp(T-y/dy,.02,age); }
    since = age-T; float dur = .10+rad*13.; if(since > dur){ gone(); return; } E1 = exp(-kd*T); L1 = (1.-E1)/kd; p = p0+vel*L1; p.xz += blow*T*T; p.y = b.w; since /= dur; vKind = 1.; }
  vec4 E = viewMatrix*vec4(p,1.); vZ = -E.z; if(vZ < .35){ gone(); return; }
  // However big the splash, the car stays in sight: most of what flies between it and the camera is left out.
  vec3 cam = cameraPosition, ax = uCarPos+vec3(0.,.4,0.)-cam; float L = length(ax); ax /= L; float al = dot(p-cam,ax), dl = length(p-cam-ax*al), keep = mix(1.,mix(.16,1.,smoothstep(.25,2.1,dl)),smoothstep(L+.9,L-.7,al)); if(h2.y > keep){ gone(); return; }
  float px = 1.15/(projectionMatrix[1][1]*uRes.y)*vZ, wd = max(rad,px), thin = rad/wd; vec2 o; vQ = position.xy;
  if(vKind > .5){ float up = sin(3.14159*min(1.,since*1.15)); o = vec2(position.x*max(rad*(3.+9.*since),px), (position.y*.5+.5)*max(rad*13.*up,px*1.5)); thin = min(1.,thin*3.)*(1.-since); }
  else { vec2 vv = (viewMatrix*vec4(V,0.)).xy; float l = length(vv); vec2 dir = l > .2 ? vv/l : vec2(0.,1.); float str = l*.0085+.085*exp(-age*7.)*(.4+h.z)*step(mode,2.5); o = dir*position.y*(wd+str*.5)+vec2(-dir.y,dir.x)*position.x*wd; thin *= 1./(1.+str*1.1/(wd*2.+.010)*.35); }
  E.xy += o; gl_Position = projectionMatrix*E;
  // Light: what the drop scatters, brightest looking into the sun. Deep in the splash it is dimmer than at its edges.
  vec4 sc4 = uSM1*vec4(p,1.); vec3 sc = sc4.xyz/sc4.w; float sh = max(abs(sc.x-.5),abs(sc.y-.5)) < .49 ? texture(tS1,vec3(sc.xy,sc.z-.0006)) : .8; vec3 dirW = normalize(p-cam); float fw = max(dot(dirW,uSunDir),0.), hi = smoothstep(.0,1.7,p.y-b.w), deep = mix(.58,1.,clamp(hi*.75+(1.-fin)*.18+h2.z*.35,0.,1.));
  vec3 col = t.rgb*(uAmbient*(1.25+.75*hi)+uSunColor*sh*(.13+.12*h.z+.95*pow(fw,6.)))*deep; float gl = step(.90,h2.z)*pow(.5+.5*sin(age*(30.+50.*h.x)+h.y*40.),6.); col += uSunColor*sh*gl*(.35+1.6*pow(fw,3.)); col += uAmbient*(.16+.42*h.z*h.z)*(.6+.4*hi);      // wet is shiny, however muddy: a little of the sky in every drop
  vec3 hd = p-uHeadP; float toward = max(-dot(dirW,uHeadD),0.); col += lampsAt(p)*(t.rgb*.62+.10)*(1.+2.6*toward*toward) + uHeadC*t.rgb*(.10/(1.+dot(hd,hd)*.42));     // spray in the beam blazes, and lights up what is round it
  // Sunlight broken into its colours, forty-two degrees from the shadow of your own head.
  float bow = acos(clamp(dot(dirW,-uSunDir),-1.,1.))*57.2958; vec3 rb = vec3(exp(-pow((bow-42.2)/1.0,2.)),exp(-pow((bow-41.1)/1.0,2.)),exp(-pow((bow-40.0)/1.1,2.))); col += rb*uSunColor*sh*.11;
  vec4 fg = atmosphere(dirW,length(p-cam),uEyeY); float al2 = clamp(thin,0.,1.)*smoothstep(.35,1.3,vZ)*smoothstep(${LIFE.toFixed(1)},${(LIFE - 0.5).toFixed(1)},age)*mix(.95,.72,smoothstep(.0,.5,age)); vC = vec4(mix(fg.rgb,col,fg.a),al2);
}`,
      fragmentShader: /* glsl */`uniform sampler2D tDepth; uniform vec2 uNF, uRes; varying vec2 vQ; varying float vZ, vKind; varying vec4 vC;
void main(){ float s; if(vKind > .5){ float y = vQ.y*.5+.5, x = abs(vQ.x), rim = .25+.75*x*x; s = smoothstep(1.,.75,x)*smoothstep(rim+.12,rim-.25,y)*(.45+.55*x); } else { float x = vQ.x/sqrt(max(1.-vQ.y*vQ.y,.02)); s = 1.-smoothstep(.45,1.,abs(x)); }
  float a = s*vC.a; if(a < .01) discard; float d = texture2D(tDepth,gl_FragCoord.xy/uRes).r, z = uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x)); if(z < vZ-.02*step(.5,vKind)*vZ) discard; gl_FragColor = vec4(vC.rgb*a,a); }` });
    this.mesh = new THREE.Mesh(g, m); this.mesh.frustumCulled = false; this.mesh.layers.enableAll(); this.mesh.visible = false; scene.add(this.mesh); this.dirty = false;
  }

  clear() { for (let i = 0; i < ROWS; i++) this.D[i * TX * 4 + 3] = -99; this.n = 0; this.dirty = true; }

  /** One shot: from (x, y, z), spread back over the last (dx, dz) metres and span seconds. O points outwards, F forwards. dist: how far this emitter has come. */
  shoot(from, x, y, z, dx, dz, span, ox, oz, fx, fz, speed, k, dist, col, ago = 0) {
    const i = this.head = (this.head + 1) % ROWS, D = this.D; let o = i * TX * 4; this.n = Math.min(ROWS - 1, this.n + 1); this.serial = (this.serial + 1) % 900000;
    D[o++] = x; D[o++] = y; D[o++] = z; D[o++] = this.now - ago; D[o++] = dx; D[o++] = dz; D[o++] = span; D[o++] = y - 0.01; D[o++] = ox; D[o++] = oz; D[o++] = fx; D[o++] = fz; D[o++] = Math.min(speed, 38); D[o++] = k; D[o++] = from; D[o++] = this.serial; D[o++] = col[0]; D[o++] = col[1]; D[o++] = col[2]; D[o++] = dist; this.dirty = true;
  }

  update(dt, camera, shadows) {
    this.now += dt; const D = this.D; while (this.n > 0 && this.now - D[((this.head - this.n + 1 + ROWS) % ROWS) * TX * 4 + 3] > LIFE) this.n--;
    const l = shadows.lights[1].shadow, u = this.u; u.uNow.value = this.now; u.uHead.value = this.head; u.uEyeY.value = camera.matrixWorld.elements[13] + U.uOrigin.value.y; u.tS1.value = l.map ? l.map.depthTexture : null; u.uSM1.value.copy(l.matrix);
    this.g.instanceCount = this.n * this.drops; this.mesh.visible = this.n > 0 && !!l.map; if (this.dirty) { this.tex.needsUpdate = true; this.dirty = false; }
  }
}
