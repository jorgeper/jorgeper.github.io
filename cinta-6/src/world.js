// The house: shell, props, doors, collisions, lamp and dust.
import * as THREE from 'three';
import {GLTFLoader} from '../vendor/three/loaders/GLTFLoader.js';
import {shell,plain,vcol,patchProp,U} from './mats.js';
const gl=new GLTFLoader();const load=f=>new Promise((r,e)=>gl.load(f,r,undefined,e));
const PI2=Math.PI;
export class World{
  constructor(){this.scene=new THREE.Scene();this.rooms={};this.ops={};this.lib={};this.solids=[];this.named={};this.hid=[];this.movable=[]}
  async load(onp=()=>{}){
    const [L,P]=await Promise.all(['src/level.json','src/props.json'].map(f=>fetch(f).then(r=>r.json())));this.L=L;this.P=P;
    for(const r in L.rooms){const g=new THREE.Group();g.name=r;this.scene.add(g);this.rooms[r]=g}
    for(const o of L.openings){const g=new THREE.Group();g.name='op_'+o.id;this.scene.add(g);this.ops[o.id]={...o,group:g}}
    const names=[...new Set([...P.map(p=>p.m),'door','portal','tablas','gate_frame','gate_leaf','padlock','cortina','muneca','muneca_cabeza','cinta','bateria'])];let n=0;const tot=names.length+1;
    const [house]=await Promise.all([load('assets/house.glb').then(g=>(onp(++n/tot),g)),...names.map(async k=>{const g=await load(`assets/props/${k}.glb`).catch(()=>null);if(!g){console.warn("missing prop",k);return}this.lib[k]=this.prep(g.scene);onp(++n/tot)})]);
    for(const m of[...house.scene.children]){const [,a,mat]=m.name.split('__');m.material=shell(mat);m.receiveShadow=true;m.castShadow=true;(a.startsWith('op_')?this.ops[a.slice(3)].group:this.rooms[a]).add(m)}
    for(const p of P)if(this.lib[p.m])this.place(p);
    this.buildDoors();this.buildDecals();this.buildLamp();this.buildDust();this.buildField();
  }
  prep(s){s.traverse(o=>{if(!o.isMesh)return;o.castShadow=o.receiveShadow=true;const m=o.material;if(m.map||m.normalMap){m.metalness*=.55;if(m.normalMap)m.normalScale.setScalar(1);if(m.transparent&&m.opacity>=1){m.alphaTest=.4;m.transparent=false}for(const k of['map','normalMap','roughnessMap'])if(m[k])m[k].anisotropy=4;if(m.roughnessMap&&m.metalnessMap){}patchProp(m)}else o.material=o.geometry.attributes.color&&/^(sabana|jamon|muerto|soga|hierro_vc|arpillera)$/.test(m.name)?vcol(m.name):plain(m.name)});return s}
  make(name){return this.lib[name].clone()}
  place(p){
    const o=this.make(p.m);o.position.fromArray(p.p);const r=p.r??0;Array.isArray(r)?o.rotation.set(r[0],r[1],r[2],'YXZ'):o.rotation.y=r;const s=p.s??1;Array.isArray(s)?o.scale.fromArray(s):o.scale.setScalar(s);
    if(p.tint)o.traverse(m=>{if(m.isMesh){m.material=m.material.clone();m.material.color.multiply(new THREE.Color(p.tint));patchProp(m.material)}});
    this.rooms[p.room].add(o);o.pr=p;if(p.m.startsWith('wheelchair')){this.movable.push(o);if(p.id)this.named[p.id]=o;return o}if(p.id){this.named[p.id]=o;o.userData=p}
    if(p.col){o.updateMatrixWorld(true);if(Array.isArray(p.col))this.solids.push({x0:p.p[0]-p.col[0]/2,x1:p.p[0]+p.col[0]/2,z0:p.p[2]-p.col[1]/2,z1:p.p[2]+p.col[1]/2});else{const b=new THREE.Box3().setFromObject(o),k=.02;this.solids.push({x0:b.min.x+k,x1:b.max.x-k,z0:b.min.z+k,z1:b.max.z-k,id:p.id})}}
    return o;
  }
  buildDoors(){
    this.doors={};
    const add=(id,model,x,z,rot,w,grp,o={})=>{const pivot=new THREE.Group();pivot.position.set(x,o.y||0,z);pivot.rotation.y=rot;const m=this.make(model);m.scale.set(...(o.scale||[1,1,1]));pivot.add(m);this.ops[grp]?this.ops[grp].group.add(pivot):this.scene.add(pivot);
      this.doors[id]={id,pivot,base:rot,ang:0,target:0,w,model:m,max:o.max??1.75,dir:o.dir??1,locked:!!o.locked}};
    // hinge positions: leaves sit flush with the corridor face
    const D=this.ops;
    add('salon','door',-.95,D.salon.c-D.salon.w/2+.02,-Math.PI/2,.93,'salon',{dir:-1,scale:[1.02,1,1]});
    add('dorm','door',.95,D.dorm.c+D.dorm.w/2,Math.PI/2,.9,'dorm',{dir:-1});
    add('nina','door',.95,D.nina.c+D.nina.w/2,Math.PI/2,.9,'nina',{dir:-1});
    add('barricada','door',-.95,D.barricada.c-D.barricada.w/2,-Math.PI/2,.9,'barricada',{dir:-1});
    add('bodega','tablas',D.bodega.c-D.bodega.w/2,-14.15,0,.85,'bodega',{dir:1});
    add('portalA','portal',-.75,.18,0,.745,'front',{dir:1});add('portalB','portal',.75,.18,0,-.745,'front',{dir:-1,scale:[-1,1,1]});
    const gf=this.make('gate_frame');gf.position.set(0,0,this.GZ=-9.95);this.rooms.pasillo.add(gf);
    this.doors.gate=(()=>{const pv=new THREE.Group();pv.position.set(-.39,0,this.GZ);const m=this.make('gate_leaf');pv.add(m);this.rooms.pasillo.add(pv);return{id:'gate',pivot:pv,base:0,ang:0,target:0,w:.8,model:m,max:1.5,dir:1,locked:true}})();
    const pl=this.make('padlock');pl.position.set(.37,1.0,.06);this.doors.gate.pivot.add(pl);pl.position.x=.76;this.padlock=pl;
    const c=this.make('cortina');c.position.set(D.cortina.c,0,-9.35);D.cortina.group.add(c);this.cortina=c;
  }
  decal(name,w,h){
    const tl=this.tl||(this.tl=new THREE.TextureLoader()),C=this.dm||(this.dm={});
    const m=C[name]||(C[name]=(()=>{const t=tl.load(`assets/dec/${name}.webp`);t.colorSpace=THREE.SRGBColorSpace;t.anisotropy=8;const wet=/charco|arrastre|churretes|mano|pie/.test(name);return patchProp(new THREE.MeshStandardMaterial({map:t,transparent:true,depthWrite:false,roughness:wet?.28:.85,polygonOffset:true,polygonOffsetFactor:-2,polygonOffsetUnits:-2,side:name==='telarana'?THREE.DoubleSide:THREE.FrontSide}))})());
    const o=new THREE.Mesh(this.pg||(this.pg=new THREE.PlaneGeometry(1,1)),m);o.scale.set(w,h,1);o.receiveShadow=true;return o;
  }
  buildDecals(){for(const d of this.L.decals){const o=this.decal(d.d,d.w,d.h);o.position.fromArray(d.p);d.flat?o.rotation.set(-Math.PI/2,0,d.r[1]):o.rotation.set(...d.r);if(d.on)this.doors[d.on].model.add(o);else this.rooms[d.room].add(o)}}
  setDoor(id,open,instant){const d=this.doors[id];d.target=open?d.max*d.dir:0;if(instant){d.ang=d.target;d.pivot.rotation.y=d.base+d.ang}}
  updateDoors(dt){for(const k in this.doors){const d=this.doors[k];if(Math.abs(d.ang-d.target)>.001){d.ang+=(d.target-d.ang)*Math.min(1,dt*(d.speed||2.2));d.pivot.rotation.y=d.base+d.ang}}}
  buildLamp(){
    const c=document.createElement('canvas');c.width=c.height=256;const g=c.getContext('2d');g.fillStyle='#000';g.fillRect(0,0,256,256);
    // uneven IR LED pattern: hot centre, faint ring, soft square edge
    let r=g.createRadialGradient(124,132,4,128,128,128);r.addColorStop(0,'#fff');r.addColorStop(.18,'#e6e6e6');r.addColorStop(.42,'#a2a2a2');r.addColorStop(.60,'#747474');r.addColorStop(.68,'#7c7c7c');r.addColorStop(.86,'#303030');r.addColorStop(1,'#000');g.fillStyle=r;g.fillRect(0,0,256,256);
    const ck=new THREE.CanvasTexture(c);ck.colorSpace=THREE.NoColorSpace;
    const l=this.lamp=new THREE.SpotLight(0xffffff,0,0,.74,1,1.75);l.map=ck;l.castShadow=true;l.shadow.mapSize.set(1024,1024);l.shadow.camera.near=.06;l.shadow.camera.far=16;l.shadow.bias=-.0006;l.shadow.normalBias=.012;l.shadow.radius=3;
    this.scene.add(l,l.target);
  }
  /** attach the lamp to a camera pose (it sits beside the lens, so shadows peek out from behind things) */
  aimLamp(cam){const l=this.lamp;l.position.set(.075,-.055,.0).applyMatrix4(cam.matrixWorld);l.target.position.set(.02,-.02,-3).applyMatrix4(cam.matrixWorld);l.target.updateMatrixWorld()}
  buildDust(){
    const n=700,g=new THREE.BufferGeometry(),p=new Float32Array(n*3),a=new Float32Array(n);for(let i=0;i<n*3;i++)p[i]=Math.random();for(let i=0;i<n;i++)a[i]=Math.random();
    g.setAttribute('position',new THREE.BufferAttribute(p,3));g.setAttribute('a',new THREE.BufferAttribute(a,1));
    const m=this.dustMat=new THREE.ShaderMaterial({transparent:true,depthWrite:false,blending:THREE.AdditiveBlending,uniforms:{uT:{value:0},uI:{value:0},uC:{value:new THREE.Vector3()},uH:{value:700},uA:{value:0}},
      vertexShader:`attribute float a;uniform float uT,uH;uniform vec3 uC;varying float vB;const float L=3.2;void main(){vec3 d=vec3(sin(a*40.+uT*.17),-.35+.4*sin(a*90.+uT*.11),cos(a*70.+uT*.13))*.05*uT*.35;d+=.03*vec3(sin(uT*.9+a*50.),sin(uT*.7+a*80.),cos(uT*.8+a*20.));vec3 q=fract(position+(d-uC)/L)*L-L*.5+uC;vec4 v=viewMatrix*vec4(q,1.);float z=max(-v.z,.02);gl_Position=projectionMatrix*v;float s=(.0016+.0022*a*a);float foc=abs(1./z-1./2.2)*.0040;float px=(s/z+foc)*uH*projectionMatrix[1][1]*.5;gl_PointSize=clamp(px,1.2,46.);float ar=max(px*px,1.4);vB=.45*(s*s/z/z)*uH*uH*projectionMatrix[1][1]*projectionMatrix[1][1]*.25/ar/(z*z)*smoothstep(1.7,1.,z)*smoothstep(.05,.16,z);}`,
      fragmentShader:`uniform float uI;varying float vB;void main(){vec2 d=gl_PointCoord-.5;float r=length(d)*2.;gl_FragColor=vec4(vec3(vB*uI*smoothstep(1.,.75,r)*(.65+.5*r)),1.);}`});
    this.dust=new THREE.Points(g,m);this.dust.frustumCulled=false;this.scene.add(this.dust);
  }
  // ---- collisions: distance to the nearest obstacle on a 5 cm grid
  buildField(){
    const G=this.G={x0:-9.2,z0:-25.2,s:.05};G.w=Math.round((6.4+9.2)/G.s);G.h=Math.round(26/G.s);const {w,h,s}=G,free=new Uint8Array(w*h);
    const fill=(x0,x1,z0,z1,v)=>{for(let j=Math.max(0,Math.ceil((z0-G.z0)/s-.5));j<Math.min(h,(z1-G.z0)/s-.5);j++)for(let i=Math.max(0,Math.ceil((x0-G.x0)/s-.5));i<Math.min(w,(x1-G.x0)/s-.5);i++)free[j*w+i]=v};
    for(const k in this.L.rooms){const r=this.L.rooms[k];fill(r.x[0],r.x[1],r.z[0],r.z[1],1)}
    for(const o of this.L.openings){if(o.window)continue;const a=o.at[0]-.02,b=(o.id==='front'?.1:o.at[1])+.02;o.axis==='z'?fill(o.c-o.w/2,o.c+o.w/2,a,b,1):fill(a,b,o.c-o.w/2,o.c+o.w/2,1)}
    fill(-.8,-.40,this.GZ-.04,this.GZ+.04,0);fill(.40,.8,this.GZ-.04,this.GZ+.04,0);
    for(const b of this.solids)if(!b.off)fill(b.x0,b.x1,b.z0,b.z1,0);
    G.free=free;const INF=1e9,d=new Float32Array(w*h);for(let i=0;i<w*h;i++)d[i]=free[i]?INF:0;
    const f=new Float32Array(Math.max(w,h)),v=new Int32Array(f.length),zz=new Float32Array(f.length+1);
    const edt=(n,get,set)=>{for(let q=0;q<n;q++)f[q]=get(q);let k=0;v[0]=0;zz[0]=-INF;zz[1]=INF;for(let q=1;q<n;q++){let t;do{const r=v[k];t=(f[q]+q*q-f[r]-r*r)/(2*q-2*r)}while(t<=zz[k]&&--k>-1);k++;v[k]=q;zz[k]=t;zz[k+1]=INF}k=0;for(let q=0;q<n;q++){while(zz[k+1]<q)k++;set(q,(q-v[k])**2+f[v[k]])}};
    for(let i=0;i<w;i++){const t=new Float32Array(h);edt(h,q=>d[q*w+i],(q,x)=>t[q]=x);for(let q=0;q<h;q++)d[q*w+i]=t[q]}
    for(let j=0;j<h;j++){const t=new Float32Array(w);edt(w,q=>d[j*w+q],(q,x)=>t[q]=x);d.set(t,j*w)}
    for(let i=0;i<w*h;i++)d[i]=Math.sqrt(d[i])*s;G.d=d;
  }
  dist(x,z){const G=this.G,u=(x-G.x0)/G.s-.5,v=(z-G.z0)/G.s-.5,i=Math.floor(u),j=Math.floor(v);if(i<0||j<0||i>=G.w-1||j>=G.h-1)return 0;const a=u-i,b=v-j,k=j*G.w+i,d=G.d;return (d[k]*(1-a)+d[k+1]*a)*(1-b)+(d[k+G.w]*(1-a)+d[k+G.w+1]*a)*b}
  /** push a circle out of walls, furniture and closed doors */
  collide(p,rad){
    for(let n=0;n<4;n++){const d=this.dist(p.x,p.z);if(d>=rad)break;const e=.04;let gx=this.dist(p.x+e,p.z)-this.dist(p.x-e,p.z),gz=this.dist(p.x,p.z+e)-this.dist(p.x,p.z-e);const l=Math.hypot(gx,gz)||1;p.x+=gx/l*(rad-d);p.z+=gz/l*(rad-d)}
    for(const k in this.doors){const D=this.doors[k];if(Math.abs(D.ang)>.9&&k!=='gate')continue;const a=D.pivot.rotation.y,c=Math.cos(a),s=-Math.sin(a),ox=D.pivot.position.x,oz=D.pivot.position.z;let t=((p.x-ox)*c+(p.z-oz)*s)/D.w;t=Math.max(0,Math.min(1,t));const qx=ox+c*D.w*t,qz=oz+s*D.w*t,dx=p.x-qx,dz=p.z-qz,l=Math.hypot(dx,dz),r=rad*.8+.03;if(l<r&&l>1e-5){p.x+=dx/l*(r-l);p.z+=dz/l*(r-l)}}
  }
  floorY(x,z){if(z<-18.6)if(x<-1.2)return -3;const s=this.L.rooms.escalera;if(x<-4.8&&x>-6.2&&z<-14.3&&z>=-18.6)return Math.max(-3,-3*((-14.3-z)/4.3)-.08);return 0}
  roomAt(x,z){for(const k in this.L.rooms){const r=this.L.rooms[k];if(x>=r.x[0]&&x<=r.x[1]&&z>=r.z[0]&&z<=r.z[1])return k}for(const o of this.L.openings){const a=o.at[0],b=o.at[1],h=o.w/2;if(o.axis==='z'?(z>=a&&z<=b&&Math.abs(x-o.c)<=h):(x>=a&&x<=b&&Math.abs(z-o.c)<=h))return o.a}return null}
  /** Draw only what the lens or its lamp can reach through the openings that are not shut. Works on the floor plan: every doorway narrows the
      visible angle, and each object of a room is tested against the angles that reach that room. Call uncull() after drawing. */
  cull(room,cam){
    if(!cam||this.noPortals)return this.cullRooms(room);
    const C=cam.position,e=cam.matrixWorld.elements,yaw=Math.atan2(-e[8],-e[10]),wrap=a=>Math.atan2(Math.sin(a),Math.cos(a)),rel=(x,z)=>wrap(Math.atan2(x-C.x,z-C.z)-yaw);
    const tilt=Math.min(1,Math.abs(e[9])),half=tilt>.75?PI2:Math.min(PI2,Math.max(.78,Math.atan(Math.tan(cam.fov*Math.PI/360)*cam.aspect*1.12))/Math.max(.35,1-tilt)+.10),seen=new Map();
    const visit=(r,a,b,from,n)=>{if(!seen.has(r))seen.set(r,[]);seen.get(r).push([a,b]);if(n>5)return;
      for(const o of this.L.openings){if(o===from||o.window||!o.b||(o.a!==r&&o.b!==r))continue;const d=this.doors[o.id];if(d&&Math.abs(d.ang)<=.02)continue;
        const h=o.w/2+.06,s0=o.at[0]-.02,s1=o.at[1]+.02,q=o.axis==='z'?[o.c-h,o.c+h,s0,s1]:[s0,s1,o.c-h,o.c+h];const dx=Math.max(q[0]-C.x,0,C.x-q[1]),dz=Math.max(q[2]-C.z,0,C.z-q[3]);let lo=a,hi=b;
        if(Math.hypot(dx,dz)>.35){const A=[rel(q[0],q[2]),rel(q[0],q[3]),rel(q[1],q[2]),rel(q[1],q[3])];let mn=Math.min(...A),mx=Math.max(...A);if(mx-mn>Math.PI)continue;lo=Math.max(a,mn-.03);hi=Math.min(b,mx+.03);if(lo>=hi)continue}
        visit(o.a===r?o.b:o.a,lo,hi,o,n+1)}};
    visit(room,-half,half,null,0);
    for(const k in this.rooms){const g=this.rooms[k],I=seen.get(k);g.visible=!!I;if(!I)continue;
      for(const o of g.children){if(!o.visible)continue;let s=o.userData.ball;if(!s||s.x!==o.position.x||s.z!==o.position.z){o.updateWorldMatrix(true,true);const b=new THREE.Box3().setFromObject(o);if(b.isEmpty())continue;s=o.userData.ball={x:o.position.x,z:o.position.z,cx:(b.min.x+b.max.x)/2,cz:(b.min.z+b.max.z)/2,r:Math.hypot(b.max.x-b.min.x,b.max.z-b.min.z)/2+.05}}
        const d=Math.hypot(s.cx-C.x,s.cz-C.z);if(d<=s.r+.2)continue;const m=rel(s.cx,s.cz),w=Math.asin(Math.min(1,s.r/d));if(!I.some(([a,b])=>m+w>=a&&m-w<=b)){o.visible=false;this.hid.push(o)}}}
    for(const k in this.ops){const o=this.ops[k];o.group.visible=seen.has(o.a)||seen.has(o.b)}
  }
  uncull(){for(const o of this.hid)o.visible=true;this.hid.length=0}
  cullRooms(room,extra=[]){
    const vis=new Set([room,...extra]);const open=o=>{if(o.window||!o.b)return false;const d=this.doors[o.id];return !d||Math.abs(d.ang)>.02};
    const L=this.L.openings;const link=r=>L.filter(o=>(o.a===r||o.b===r)&&open(o)).map(o=>o.a===r?o.b:o.a);
    for(const r of[...vis])for(const a of link(r)){vis.add(a);if(a==='pasillo'||a==='cocina'||a==='salon'||a==='escalera')for(const b of link(a))vis.add(b)}
    for(const k in this.rooms)this.rooms[k].visible=vis.has(k);for(const k in this.ops){const o=this.ops[k];o.group.visible=vis.has(o.a)||vis.has(o.b)}
    this.vis=vis;
  }
}
