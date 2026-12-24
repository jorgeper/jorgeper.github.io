// Angustias. A rigged body posed procedurally: planted feet, limbs aimed bone by bone, time that skips.
import * as THREE from 'three';
import {GLTFLoader} from '../vendor/three/loaders/GLTFLoader.js';
import {U} from './mats.js';
const V=(x=0,y=0,z=0)=>new THREE.Vector3(x,y,z),Q=()=>new THREE.Quaternion();
const a=V(),b=V(),c=V(),d=V(),q1=Q(),q2=Q(),q3=Q(),eu=new THREE.Euler();const clamp=(x,l=0,h=1)=>Math.max(l,Math.min(h,x)),lerp=(p,q,t)=>p+(q-p)*t,ss=(l,h,x)=>{x=clamp((x-l)/(h-l));return x*x*(3-2*x)};
const n1=(()=>{const r=Array.from({length:256},(_,i)=>Math.abs(Math.sin(i*127.1)*43758.5)%1);return x=>{const i=Math.floor(x),f=x-i,u=f*f*(3-2*f);return lerp(r[i&255],r[(i+1)&255],u)*2-1}})();
const FI=['th','f1','f2','f3','f4'];
export const cu={uReveal:{value:1},uEye:{value:0},uSide:{value:0},uSpec:{value:.30}};
export class Creature{
  constructor(){this.root=new THREE.Group();this.root.visible=false;this.pos=V();this.yaw=0;this.mode='stand';this.t=0;this.vis=true;this.jaw=0;this.p={hunch:.35,tilt:.5,arms:0,crawl:0,lean:0,reach:0,look:1};this.target=V();this.hold=0;this.feet=[];this.onStep=null;this.speed=0;this.skip=0;this.lift=.4588}
  async load(){
    const g=await new Promise((r,e)=>new GLTFLoader().load('assets/cre/criatura.glb',r,undefined,e));this.model=g.scene;this.root.add(g.scene);
    const tl=new THREE.TextureLoader(),T=(n,s)=>{const t=tl.load(`assets/cre/${n}.webp`);t.flipY=false;t.colorSpace=s?THREE.SRGBColorSpace:THREE.NoColorSpace;t.anisotropy=8;return t};
    const patch=(m,extra='')=>{m.onBeforeCompile=s=>{Object.assign(s.uniforms,U,cu);s.fragmentShader=s.fragmentShader.replace('#include <common>','#include <common>\nuniform float uReveal,uEye,uSide,uSpec;uniform vec3 uAmb;')
      .replace('#include <lights_fragment_end>',`#include <lights_fragment_end>
        {float rv=uReveal;float sd=smoothstep(-.10,.55,normal.x*sign(uSide)+.25*normal.y);rv*=mix(1.,sd+.06,abs(uSide));reflectedLight.directDiffuse*=rv;reflectedLight.directSpecular*=mix(uSpec,1.,rv);reflectedLight.indirectDiffuse+=diffuseColor.rgb*uAmb*.4*rv;}${extra}`)};m.customProgramCacheKey=()=>'cre'+extra.length;return m};
    const S=THREE.MeshStandardMaterial;
    const M={cuerpo:patch(new S({map:T('cuerpo_diff',1),normalMap:T('cuerpo_nor'),roughnessMap:T('cuerpo_arm')})),cara:patch(new S({map:T('cara_diff',1),normalMap:T('cara_nor'),roughnessMap:T('cara_arm')})),
      vestido:patch(new S({map:T('vestido_diff',1),normalMap:T('vestido_nor'),roughness:.9,alphaTest:.5,side:THREE.DoubleSide})),pelo:patch(new S({map:T('pelo_diff',1),roughness:.34,alphaTest:.32,side:THREE.DoubleSide})),
      piel:patch(new S({color:0x553322,roughness:.4})),encia:patch(new S({color:0x3d1512,roughness:.18,vertexColors:true})),diente:patch(new S({color:0x9a8a66,roughness:.22,vertexColors:true})),
      ojo:patch(new S({map:T('ojo_diff',1),roughness:.06}),`{vec3 vv=normalize(vViewPosition);float er=length(vMapUv-.5)*2.;float far=clamp(vViewPosition.z/5.,0.,1.);float k=smoothstep(mix(.30,.62,far),mix(.08,.10,far),er)*pow(max(dot(normal,vv),0.),3.);totalEmissiveRadiance+=vec3(1.)*k*uEye;}`)};
    this.M=M;this.morphs=[];g.scene.traverse(o=>{if(o.isMesh){o.material=M[o.material.name]||M.piel;o.castShadow=o.receiveShadow=true;o.frustumCulled=false;if(o.morphTargetInfluences)this.morphs.push(o)}});
    this.rig(g);
  }
  rig(g){
    this.B={};g.scene.updateMatrixWorld(true);g.scene.traverse(o=>{if(o.isBone){const r=this.B[o.name]={o,rq:o.getWorldQuaternion(Q()),rp:o.getWorldPosition(V()),name:o.name,parent:o.parent.isBone?o.parent.name:null,cur:Q()};}});
    for(const k in this.B){const B=this.B[k];const ch=B.o.children.find(x=>x.isBone);B.dir=V(0,1,0).applyQuaternion(B.rq);B.len=ch?this.B[ch.name].rp.distanceTo(B.rp):.05}
    // named chains: the child listed first is not always the next joint
    const L=(p,q)=>{this.B[p].len=this.B[q].rp.distanceTo(this.B[p].rp);this.B[p].dir.copy(this.B[q].rp).sub(this.B[p].rp).normalize()};
    for(const s of['L','R']){L('thigh'+s,'shin'+s);L('shin'+s,'foot'+s);L('foot'+s,'toe'+s);L('uarm'+s,'farm'+s);L('farm'+s,'farmb'+s);L('farmb'+s,'hand'+s);L('clav'+s,'uarm'+s);L('hand'+s,'f20'+s);for(const f of FI)for(const i of[0,1])L(f+i+s,f+(i+1)+s)}
    this.order=[];const walk=o=>{if(o.isBone)this.order.push(o.name);o.children.forEach(walk)};walk(g.scene);
    this.leg=this.B.thighL.len+this.B.shinL.len;this.ank=.10;this.hipOff=V().copy(this.B.thighL.rp).sub(this.B.hips.rp);this.head=V();this.eyeW=V();
    this.reset(V(),0);
  }
  reset(p,yaw){this.pos.copy(p);this.yaw=yaw;this.drawPos=p.clone();this.drawYaw=yaw;this.hold=0;this.feet=[0,1,2,3].map(i=>({p:this.home(i,V()),from:V(),to:V(),t:1,yaw}))}
  home(i,o){const hand=i>1,s=i%2?-1:1,cr=this.p.crawl;const x=hand?.34*s:lerp(.13,.30,cr)*s,z=hand?.62:lerp(.0,-.42,cr),cy=Math.cos(this.yaw),sy=Math.sin(this.yaw);return o.set(this.pos.x+x*cy+z*sy,this.pos.y,this.pos.z-x*sy+z*cy)}
  // desired orientation of a bone in model space
  setQ(n,q){const B=this.B[n];B.cur.copy(q);const pq=B.parent?this.B[B.parent].cur:this.baseQ;B.o.quaternion.copy(q1.copy(pq).invert()).multiply(q)}
  aim(n,dir,tw=0){const B=this.B[n];q2.setFromUnitVectors(B.dir,dir);if(tw)q2.premultiply(q3.setFromAxisAngle(dir,tw));this.setQ(n,q2.multiply(B.rq))}
  jpos(n,o){this.B[n].o.updateWorldMatrix(true,false);return o.setFromMatrixPosition(this.B[n].o.matrixWorld)}
  /** two bone reach; all vectors in world space, model is axis aligned with the world except for yaw */
  ik(n1_,n2_,from,to,pole,out){
    const A=this.B[n1_].len,Bl=out?.l2??this.B[n2_].len;a.copy(to).sub(from);let L=a.length();a.divideScalar(L||1);L=Math.min(L,(A+Bl)*.999);const x=(A*A-Bl*Bl+L*L)/(2*L),h=Math.sqrt(Math.max(0,A*A-x*x));
    b.copy(pole).addScaledVector(a,-pole.dot(a)).normalize();c.copy(a).multiplyScalar(x).addScaledVector(b,h);d.copy(a).multiplyScalar(L).sub(c).normalize();c.normalize();return[this.toModel(c),this.toModel(d)]
  }
  toModel(v){return v.clone().applyAxisAngle(b.set(0,1,0),-this.drawYaw)}
  update(dt,cam){
    this.t+=dt;const p=this.p,T=this.t;
    // time that skips: she holds a pose for a few frames too long, then is already somewhere else
    this.hold-=dt;const moving=this.speed>.05;
    this.steps(dt,moving);
    if(this.hold>0&&!this.kill&&!this.smooth)return;
    if(!this.kill&&!this.smooth){const r=Math.random();this.hold=moving?(r<.12?.16+Math.random()*.16:r<.5?.055:.02):(r<.03?.4:.04)}
    this.drawPos.copy(this.pos);this.drawYaw=this.yaw;const tq=moving?T:Math.floor(T*9)/9;
    const m=this.model;m.position.set(0,this.lift,0);this.root.position.copy(this.drawPos);this.root.rotation.y=this.drawYaw;this.baseQ=Q();
    const cr=p.crawl,hun=p.hunch,br=Math.sin(tq*1.35)*.5+.5,jit=()=>0;
    const tw=Math.max(0,n1(tq*.9+4)-.55)*2.2;                                           // a twitch now and then
    // --- hips
    const drop=lerp(.10+.16*hun,this.leg*.52,cr)+(moving?.035*Math.sin(T*this.speed*5.2)*(1-cr):0);const hipY=this.B.hips.rp.y+this.lift-drop;
    const H=this.B.hips.o;const par=H.parent;H.position.copy(this.hipRest||(this.hipRest=H.position.clone()));
    m.position.y=this.lift-drop;m.position.z=lerp(-.06*hun,-.42,cr)+(p.lean?0:0);m.position.x=p.lean*.22;this.root.updateMatrixWorld(true);
    const cum=Q();const bend=(n,x,y,z)=>{cum.multiply(q3.setFromEuler(eu.set(x,y,z,'YXZ')));this.setQ(n,cum.clone().multiply(this.B[n].rq))};
    const w=moving?Math.sin(T*this.speed*2.6):0;
    bend('hips',lerp(.10*hun,.95,cr),w*.10,-w*.05+p.lean*-.10);const hipQ=cum.clone();bend('spine1',lerp(.22*hun,.18,cr),-w*.07,.05*n1(tq*.5)-p.lean*.22);bend('spine2',lerp(.34*hun+.02*br,.10,cr),-w*.08,-p.lean*.28+tw*.1);bend('chest',lerp(.40*hun+.03*br,.02,cr),n1(tq*.4+9)*.06,-p.lean*.22);const chestQ=cum.clone();
    // --- neck and head: always finds the camera, never quite upright
    const roll=p.tilt+tw*.8+.05*n1(tq*.7);let look=Q().identity();
    this.jpos('neck',this.head);if(cam&&p.look){a.copy(cam).sub(this.head);a.y-=.12;a.applyAxisAngle(b.set(0,1,0),-this.drawYaw);let ya=Math.atan2(a.x,a.z),pi=-Math.atan2(a.y,Math.hypot(a.x,a.z));ya=clamp(ya,-1.9,1.9)*p.look;pi=clamp(pi,-1,1)*p.look;look.setFromEuler(eu.set(pi,ya,roll,'YXZ'))}else look.copy(chestQ).multiply(q3.setFromEuler(eu.set(.35,n1(tq*.3)*.6,roll,'YXZ')));
    const nk=chestQ.clone().slerp(look,.45);nk.multiply(q3.setFromEuler(eu.set(lerp(.30*hun,-.35,cr)+(p.reach?.25*p.reach:0),0,-roll*.25)));this.setQ('neck',nk.clone().multiply(this.B.neck.rq));if(this.kill)look.multiply(q3.setFromEuler(eu.set(n1(T*31)*.05,n1(T*27+5)*.06,n1(T*23+9)*.10)));this.setQ('head',look.clone().multiply(this.B.head.rq));
    // --- legs
    for(const[i,s]of[[0,'L'],[1,'R']]){const f=this.feet[i],sg=i?-1:1;const from=this.jpos('thigh'+s,V());d.copy(f.p);d.y+=this.ank+(f.lift||0);const sy=Math.sin(this.drawYaw),cy=Math.cos(this.drawYaw);const k=lerp(.25,1.1,cr)*sg;const pole=V(sy+cy*k,lerp(0,.5,cr),cy-sy*k);const r=this.ik('thigh'+s,'shin'+s,from,d.clone(),pole);this.aim('thigh'+s,r[0]);this.aim('shin'+s,r[1]);this.aim('foot'+s,V(.18*sg,-.55+(f.lift?.25:0)-(f.lift||0)*1.5,1).normalize());this.aim('toe'+s,V(.18*sg,-.05,1).normalize())}
    // --- arms
    for(const[i,s]of[[2,'L'],[3,'R']]){const sg=i===3?-1:1;if(p.rest){/* built in this pose: the arms go with the chest */const y=chestQ.clone().multiply(q3.setFromEuler(eu.set(.012*n1(T*.7+i),.010*n1(T*.6+i*5),0)));for(const n of['clav','uarm','farm','farmb','hand'])this.setQ(n+s,y.clone().multiply(this.B[n+s].rq));this.fingers(s,sg,V(0,.6,.7),.42,V(-sg,-.1,.25).applyQuaternion(y),0);continue}const cq=chestQ.clone();cq.slerp(q3.identity(),.5);this.setQ('clav'+s,chestQ.clone().multiply(q3.setFromEuler(eu.set(0,0,sg*(-.05-.22*p.reach)))).multiply(this.B['clav'+s].rq));
      const o1=n1(tq*.45+i*7),o2=n1(tq*.6+i*3);
      if(cr>.5||p.hand?.[s]){const f=p.hand?.[s]||this.feet[i].p;const from=this.jpos('uarm'+s,V());d.copy(f);if(!p.hand?.[s])d.y+=.06+(this.feet[i].lift||0);const l2=this.B['farm'+s].len+this.B['farmb'+s].len;const pole=V(Math.sin(this.drawYaw)*-.3+Math.cos(this.drawYaw)*sg,.55,Math.cos(this.drawYaw)*-.3-Math.sin(this.drawYaw)*sg);const r=this.ik('uarm'+s,'farm'+s,from,d.clone(),pole,{l2:l2*.965});this.aim('uarm'+s,r[0]);
        // the second elbow gives the wrong way
        const e=r[1],si=V(sg,0,0).addScaledVector(e,-sg*e.x).normalize();this.aim('farm'+s,e.clone().addScaledVector(si,.27).normalize());this.aim('farmb'+s,e.clone().addScaledVector(si,-.29).normalize());const hd=p.hand?.[s]?p.handDir||V(0,.5,1):V(.25*sg,-.25,1);this.aim('hand'+s,hd.clone().normalize());this.fingers(s,sg,hd.clone().normalize(),p.hand?.[s]?.55:.18,p.hand?.[s]?V(0,0,-1):V(0,-1,0),tq);continue}
      const R=p.reach;const sw=w*sg*.16;
      const U0=V(sg*(.17+.05*o1),-1,.10+hun*.30+sw).normalize(),F0=V(sg*(.02),-1,.30+hun*.25+.08*o2+sw).normalize(),G0=V(sg*(.12+.05*o2),-1,-.16+.1*o1).normalize(),H0=V(sg*-.05,-1,.18).normalize();
      const U1=V(sg*.95,-.10,.55).normalize(),F1=V(sg*.25,.45,1).normalize(),G1=V(sg*-.55,.05,1).normalize(),H1=V(sg*-.35,.25,1).normalize();
      this.aim('uarm'+s,U0.lerp(U1,R).normalize());this.aim('farm'+s,F0.lerp(F1,R).normalize());this.aim('farmb'+s,G0.lerp(G1,R).normalize());const hd=H0.lerp(H1,R).normalize();this.aim('hand'+s,hd);this.fingers(s,sg,hd,lerp(.22,-.05,R),V(0,-.3,lerp(-1,-.2,R)),tq);
    }
    {const j=clamp(this.jaw+(this.jaw>.05?.05*n1(T*17):0),0,1.15);for(const o of this.morphs)o.morphTargetInfluences[0]=j}
    this.root.updateMatrixWorld(true);this.jpos('head',this.head);
  }
  fingers(s,sg,hd,curl,palm,tq){for(let k=0;k<5;k++){const f=FI[k],B=this.B[f+'0'+s];const rel=B.dir.clone().applyQuaternion(q3.copy(this.B['hand'+s].rq).invert()).applyQuaternion(this.B['hand'+s].cur);const wob=.10*n1(tq*.9+k*5+(sg>0?0:40));let dd=rel.clone();for(let i=0;i<3;i++){dd=dd.clone().addScaledVector(palm,(curl+wob)*(i?1.05:.35)).normalize();this.aim(f+i+s,dd)}}}
  steps(dt,moving){
    const n=this.p.crawl>.5?4:2,sp=this.speed,str=lerp(.42,.60,this.p.crawl)*(sp>1.6?1.35:1),dur=clamp(.42/Math.max(sp,.6),.12,.34);
    const busy=i=>this.feet[i]&&this.feet[i].t<1;const h=V();
    for(let i=0;i<4;i++){const f=this.feet[i];
      if(f.t<1){f.t=Math.min(1,f.t+dt/dur);const k=f.t*f.t*(3-2*f.t);f.p.lerpVectors(f.from,f.to,k);f.lift=Math.sin(f.t*Math.PI)*(.07+.05*Math.min(sp,2));if(f.t>=1){f.lift=0;this.onStep?.(f.p,i)}continue}
      if(i>=n){this.home(i,f.p);continue}
      this.home(i,h);const e=Math.hypot(h.x-f.p.x,h.z-f.p.z);if(Math.abs(h.y-f.p.y)>.02&&e<.02)f.p.y=h.y;const pair=n===4?[3,2,1,0][i]:1-i,anti=n===4?[1,0,3,2][i]:1-i;
      if(e>(moving?str*.5:.16)&&!busy(anti)&&!(n===4&&busy((i+2)%4))){f.from.copy(f.p);f.to.copy(h);const v=sp*dur*1.0+(moving?str*.42:0);f.to.x+=Math.sin(this.yaw)*v;f.to.z+=Math.cos(this.yaw)*v;f.t=0}
    }
  }
  /** how much of her the lamp gives back */
  light(cam,nv,lamp){
    this.root.visible=nv&&this.vis;const D=cam.distanceTo(this.head);cu.uReveal.value=this.kill?(this.revealK??.85):this.rev!=null?this.rev:lerp(.17,.03,ss(.8,3.0,D));cu.uSide.value=this.side??.88;cu.uSpec.value=this.spec??.30;cu.uEye.value=nv&&!this.blind?Math.min(34,lamp*.55*(this.kill?.035:1)*(1+D*D*.10)/(.6+D*.55)):0;
  }
}

// A man in a hooded jacket: the player seen from behind, and what is left of Dani.
import {plain} from './mats.js';
export class Persona extends Creature{
  constructor(file='persona'){super();this.file=file;this.p={hunch:.10,tilt:0,arms:0,crawl:0,lean:0,reach:0,look:0};this.ank=.09}
  async load(){const g=await new Promise((r,e)=>new GLTFLoader().load(`assets/cre/${this.file}.glb`,r,undefined,e));this.model=g.scene;this.root.add(g.scene);this.morphs=[];g.scene.traverse(o=>{if(o.isMesh){o.material=plain({chaqueta:'abrigo',vaquero:'tejano'}[o.material.name]||o.material.name);o.castShadow=o.receiveShadow=true;o.frustumCulled=false}});g.scene.updateMatrixWorld(true);const b=new THREE.Box3().setFromObject(g.scene);this.lift=-b.min.y;this.tall=b.max.y-b.min.y;this.rig(g);return this}
  /** on his feet, filming: both hands up at the camcorder, his eyes on its little screen. look: how far he turns his head away from it.
   *  this.lens is where it films from, this.lcd the screen */
  stand(dt,pos,yaw,look,speed=0){this.pos.copy(pos);this.yaw=yaw;this.speed=speed;this.smooth=true;const p=this.p;p.rest=1;p.hunch=.05;p.look=1;
    if(!this.cam){const K=new THREE.MeshStandardMaterial({color:0x2a2b2e,roughness:.45}),D=new THREE.MeshStandardMaterial({color:0x0a0a0b,roughness:.35}),G=this.cam=new THREE.Group(),b=(g,x,y,z,m=K)=>{const o=new THREE.Mesh(g,m);o.position.set(x,y,z);o.castShadow=true;G.add(o);return o};
      b(new THREE.BoxGeometry(.060,.082,.150),0,0,0);b(new THREE.CylinderGeometry(.026,.030,.060,20),0,.008,.100,D).rotation.x=Math.PI/2;b(new THREE.BoxGeometry(.028,.028,.085),-.004,.056,-.030,D);b(new THREE.BoxGeometry(.044,.060,.030),0,-.004,-.088,D);b(new THREE.BoxGeometry(.012,.016,.09),0,.075,.03,D);
      /* the screen, folded out to his left and turned to his face */const L=new THREE.Group();L.position.set(.032,.006,.045);L.rotation.set(-.16,-.20,0);G.add(L);const f=new THREE.Mesh(new THREE.BoxGeometry(.090,.070,.009),K);f.position.x=.050;f.castShadow=true;L.add(f);this.lcd=new THREE.Mesh(new THREE.PlaneGeometry(.076,.057),new THREE.MeshBasicMaterial({color:0xffffff}));this.lcd.position.set(.050,0,-.0052);this.lcd.rotation.y=Math.PI;L.add(this.lcd);this.root.parent.add(G)}
    const w=this.lens||(this.lens=V()),h=yaw+look,near=1-Math.min(1,Math.abs(look)*1.6);/* down at the screen, or away into the room */this.update(dt,V(pos.x+Math.sin(h)*2,(this.head.y||pos.y+1.6)-lerp(-.04,.34,near),pos.z+Math.cos(h)*2));
    const f=V(Math.sin(yaw),0,Math.cos(yaw)),l=this.jpos('f10L',V()),r=this.jpos('f10R',V());w.copy(l).add(r).multiplyScalar(.5);w.y+=.022;w.addScaledVector(f,.012);this.cam.visible=true;this.cam.position.copy(w);this.cam.rotation.set(.02,yaw,.02,'YXZ')}
  /** both hands up, holding a camcorder at the right eye */
  film(dt,pos,yaw,pitch,speed){this.pos.copy(pos);this.yaw=yaw;this.speed=speed;this.smooth=true;const f=V(Math.sin(yaw),0,Math.cos(yaw)),r=V(-f.z,0,f.x),h=this.head.y||pos.y+1.6;const c=V(this.pos.x,h+.04,this.pos.z).addScaledVector(f,.27).addScaledVector(r,.05);this.p.hand={R:c.clone().addScaledVector(r,.07).add(V(0,-.05,0)),L:c.clone().addScaledVector(r,-.10).add(V(0,-.09,.0))};this.p.handDir=V(0,.7,.75);this.update(dt,V(pos.x,h+Math.tan(-pitch)*0,pos.z).addScaledVector(f,4).add(V(0,Math.tan(pitch)*4,0)));this.p.look=1;return c}
  /** sat against a wall, or laid out on the floor (flat=1) */
  slump(pos,yaw,flat=0,o={}){
    this.root.position.copy(pos);this.root.rotation.y=yaw;this.drawPos=pos.clone();this.drawYaw=yaw;this.baseQ=Q();const m=this.model,H=this.B.hips.o;H.position.copy(this.hipRest||(this.hipRest=H.position.clone()));m.position.set(0,-this.B.hips.rp.y+.13,0);this.root.updateMatrixWorld(true);
    const cum=Q(),bend=(n,x,y,z)=>{cum.multiply(q3.setFromEuler(eu.set(x,y,z,'YXZ')));this.setQ(n,cum.clone().multiply(this.B[n].rq))};
    if(flat){bend('hips',-1.45,0,.1);bend('spine1',-.04,0,.12);bend('spine2',0,.1,.1);bend('chest',0,.1,.05);bend('neck',-.1,.3,.2);bend('head',-.1,.5,.2);const A=(n,x,y,z)=>this.aim(n,V(x,y,z).normalize());A('thighL',.22,.02,1);A('shinL',.1,-.05,1);A('footL',.5,.6,.5);A('toeL',.4,.4,.8);A('thighR',-.18,.10,1);A('shinR',-.35,-.12,1);A('footR',-.6,.5,.5);A('toeR',-.5,.4,.7);
      for(const[s,g]of[['L',1],['R',-1]]){this.setQ('clav'+s,cum.clone().multiply(this.B['clav'+s].rq));A('uarm'+s,.35*g,.25,-1);A('farm'+s,.15*g,.0,-1);A('farmb'+s,.05*g,-.08,-1);A('hand'+s,.1*g,-.05,-1);this.fingers(s,g,V(0,0,-1),.3,V(0,-1,0),0)}
    }else{bend('hips',-.30,0,.05);bend('spine1',.12,0,.06);bend('spine2',.22,0,.08);bend('chest',.22,.05,.08);bend('neck',.30,.1,.15);bend('head',.30,.15,.28);const A=(n,x,y,z)=>this.aim(n,V(x,y,z).normalize());for(const s of['L','R'])this.setQ('clav'+s,cum.clone().multiply(this.B['clav'+s].rq));A('thighL',.35,.10,1);A('shinL',.12,-.16,1);A('footL',.45,.75,.4);A('toeL',.4,.5,.7);A('thighR',-.30,.55,.8);A('shinR',-.05,-1,.45);A('footR',-.1,-.35,1);A('toeR',-.1,0,1);
      A('uarmL',.35,-1,.25);A('farmL',.25,-.55,.8);A('farmbL',.2,-.35,.9);A('handL',.1,-.2,1);A('uarmR',-.5,-1,.1);A('farmR',-.45,-.9,.3);A('farmbR',-.3,-.45,.8);A('handR',-.3,.1,1);for(const[s,g]of[['L',1],['R',-1]])this.fingers(s,g,V(0,0,1),.35,V(0,-.4,-1),0)}
    this.root.updateMatrixWorld(true)
  }
}
