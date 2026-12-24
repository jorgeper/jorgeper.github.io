// The free left hand, his or Dani's: the right one holds the camcorder. One mesh with two morphs (grip, hook), placed by
// what it touches and by where the shoulder is. Made by tools/hand_*.py. Hand space: fingers -z, palm -y, thumb +x.
import * as THREE from 'three';
import {GLTFLoader} from '../vendor/three/loaders/GLTFLoader.js';
import {patchProp,plain} from './mats.js';
const SHOW=-.9;
const V=(x=0,y=0,z=0)=>new THREE.Vector3(x,y,z),sm=t=>{t=Math.max(0,Math.min(1,t));return t*t*(3-2*t)},lerp=(a,b,t)=>a+(b-a)*t;
const A=V(),X=V(),Y=V(),S=V(),P=V(),P2=V(),M=new THREE.Matrix4(),W=new THREE.Matrix4(),q1=new THREE.Quaternion(),up=V(0,1,0);
// where the hand waits, out of the picture, in the camera's own axes; and where it takes a tape to: the camcorder
export const OUT=V(-.17,-.40,-.24),CAM=V(.05,-.36,-.20),SEE=V(.02,-.12,-.50);
OUT.lens=CAM.lens=SEE.lens=true;
export class Mano{
  constructor(g){this.g=g;this.root=new THREE.Group();this.root.visible=false;this.s=null;this.held=null}
  async load(){
    const[G,J]=await Promise.all([new Promise((r,e)=>new GLTFLoader().load('assets/cre/mano.glb',r,undefined,e)),fetch('assets/cre/mano.json').then(r=>r.json())]);
    const skin=patchProp(new THREE.MeshStandardMaterial({vertexColors:true,color:0x8c8c8c,roughness:.55}));
    G.scene.traverse(o=>{if(!o.isMesh)return;const k=o.morphTargetInfluences;o.material=k?skin:plain('chaqueta');o.castShadow=o.receiveShadow=true;o.frustumCulled=false;if(k)this.m=o});
    this.root.add(G.scene);const v=k=>V(...J[k]);this.tape=v('tape');this.hook=v('hook');
    // the frame of the arm, and the frame of a held cassette: long side out of the hand, label to the thumb
    const a=v('arm').normalize(),x=V(1,0,0).addScaledVector(a,-a.x).normalize(),y=V().crossVectors(a,x);this.inv=new THREE.Matrix4().makeBasis(x,y,a).transpose();
    const n=v('normal').negate().normalize(),o=v('out').normalize(),z=V().crossVectors(o,n);this.tq=new THREE.Quaternion().setFromRotationMatrix(M.makeBasis(o,n,z));this.tn=n;return this}
  /** keys: {t, p: point (or function giving it), r: roll, a: grip, h: hook, c: 1 when p is the cassette and not the fingertips, k: how much the hand has the object} */
  play(keys,o={}){this.stop();this.s={K:keys,t:keys[0].t,...o};this.held=o.obj||null;if(this.held){this.held.updateWorldMatrix(true,false);this.rp=o.rp||this.held.getWorldPosition(V());this.rq=o.rq||this.held.getWorldQuaternion(new THREE.Quaternion())}}
  stop(){const e=this.s?.end;this.s=null;this.held=null;this.root.visible=false;e?.()}
  step(dt){const s=this.s;if(!s)return;s.t+=dt;this.at(s.t);if(s.t>s.K[s.K.length-1].t)this.stop()}
  pt(k,o){const p=k.p;if(p.lens)return o.copy(p).applyQuaternion(this.g.cam.quaternion).add(this.g.cam.position);return o.copy(typeof p==='function'?p():p)}
  at(t){
    const K=this.s.K;let i=0;while(i<K.length-2&&t>K[i+1].t)i++;const a=K[i],b=K[i+1],u=sm((t-a.t)/(b.t-a.t)),f=n=>lerp(a[n]||0,b[n]||0,u),C=this.g.cam;
    this.pt(a,P).lerp(this.pt(b,P2),u);if(a.arc)P.y+=a.arc*4*u*(1-u);
    // the shoulder: under the camera and to the left, whatever the camera is looking at
    const yw=Math.atan2(-(A.set(0,0,-1).applyQuaternion(C.quaternion)).x,-A.z);S.set(C.position.x-Math.cos(yw)*.20+Math.sin(yw)*.12,C.position.y-.44+(this.s.up||0),C.position.z+Math.sin(yw)*.20+Math.cos(yw)*.12);
    A.subVectors(S,P).normalize();X.copy(up).addScaledVector(A,-A.y);if(X.lengthSq()<.02)X.set(-Math.sin(yw),0,-Math.cos(yw)).addScaledVector(A,-A.dot(X));X.normalize().applyAxisAngle(A,f('r'));Y.crossVectors(A,X);
    M.makeBasis(X,Y,A).multiply(this.inv);const R=this.root,c=f('c');R.quaternion.setFromRotationMatrix(M);
    const tr=.0035;P.x+=tr*Math.sin(t*9.1)*Math.sin(t*3.3);P.y+=tr*Math.sin(t*11.7+1);
    X.copy(this.hook).lerp(this.tape,c).applyQuaternion(R.quaternion);R.position.copy(P).sub(X);R.visible=true;
    this.m.morphTargetInfluences[0]=f('a');this.m.morphTargetInfluences[1]=f('h');
    const o=this.held;if(o){const k=sm(f('k'));q1.copy(R.quaternion).multiply(this.tq);X.copy(this.tape).addScaledVector(this.tn,-.0078).applyQuaternion(R.quaternion).add(R.position);X.lerpVectors(this.rp,X,k);q1.slerpQuaternions(this.rq,q1.clone(),k);
      if(o.parent!==this.g.world.scene){o.parent.updateWorldMatrix(true,false);W.compose(X,q1,o.getWorldScale(P2)).premultiply(M.copy(o.parent.matrixWorld).invert()).decompose(o.position,o.quaternion,o.scale)}else{o.position.copy(X);o.quaternion.copy(q1)}}
  }
  // ---------- what it does
  /** takes something that lies at its place and carries it to the camcorder. see: he looks at the label first */
  pick(obj,end,see,at,up){const r=-.45,p=at||obj.getWorldPosition(V());if(!at)p.y+=.008;const K=[{t:0,p:OUT,r,c:1},{t:.48,p,r,c:1},{t:.70,p,r,c:1,a:1,k:1}];if(see)K.push({t:1.22,p:SEE,r:SHOW,c:1,a:1,k:1},{t:1.62,p:SEE,r:SHOW,c:1,a:1,k:1},{t:2.0,p:CAM,r,c:1,a:1,k:1});else K.push({t:1.2,p:CAM,r,c:1,a:1,k:1});this.play(K,{obj,end,up})}
  /** the same for something small that the game has already counted as taken: a copy of it goes with the hand */
  small(o,at){const c=o.clone();o.updateWorldMatrix(true,false);o.matrixWorld.decompose(c.position,c.quaternion,c.scale);c.visible=true;this.g.world.scene.add(c);this.pick(c,()=>c.removeFromParent(),false,at)}
  /** puts a finger on something and leaves it */
  touch(p,r=-.3){this.play([{t:0,p:OUT,r,h:.2},{t:.5,p,r,h:.35},{t:.75,p,r,h:.45},{t:1.25,p:OUT,r,h:.2}])}
  /** opens q, his own way: hook it, follow it, let go. bang: it flies open by itself */
  open(q,bang){const e=()=>q.P.localToWorld(V(...q.edge)),L=q.lead,r=q.r[0];this.play(bang?[{t:-L,p:OUT,r},{t:0,p:e(),r,h:.8},{t:.16,p:OUT,r}]:[{t:-L,p:OUT,r},{t:-.05,p:e,r,h:1},{t:q.dur*q.let,p:e,r,h:1},{t:q.dur*q.let+.5,p:OUT,r}])}
  /** Dani hides a tape in q. t: seconds since the start; v: pace. Gives the sounds their moments through on(name) */
  hide(q,t,v,obj,on){
    if(this.q!==q||t<this.lt||!this.s){const e=()=>q.P.localToWorld(V(...q.edge)),d=q.dur*.60,[r,r2]=q.r,T=[0,.5];const N=x=>T.push(T[T.length-1]+x);N(d);N(.42);N(.62);N(.34);N(.24);N(.55);N(d*.72);N(.42);
      const[t0,ta,tb,tc,td,te,tf,tg,th,ti]=T,tp=q.T.getWorldPosition(V()),tq=q.T.getWorldQuaternion(new THREE.Quaternion()),rest=tp.clone();tp.y+=.008;const ap=tp.clone().add(q.o.localToWorld(V(...q.app)).sub(q.o.localToWorld(V())));this.T=T;
      this.play([{t:t0,p:OUT,r},{t:ta,p:e,r,h:1},{t:tb,p:e,r,h:1},{t:tc,p:OUT,r:-.4,h:.2},{t:tc+.01,p:OUT,r:-.4,c:1,a:1,k:1},{t:td,p:ap,r:-.4,c:1,a:1,k:1},{t:te,p:tp,r:-.4,c:1,a:1,k:1},{t:tf,p:tp,r:-.4,c:1,a:.1,k:0},{t:tf+(tg-tf)*.5,p:ap,r:lerp(-.4,r2,.5),c:.5},{t:tg,p:e,r:r2,h:.6},{t:th,p:e,r:r2,h:.6},{t:ti,p:OUT,r:r2}],{obj,rp:rest,rq:tq,up:q.up});this.q=q}
    this.lt=t;t*=v;const T=this.T;if(t>=T[9]){this.root.visible=false;this.g.abrir.set(q,0);obj.visible=false;return}
    this.g.abrir.set(q,t<T[7]?sm((t-T[1])/(T[2]-T[1])):1-sm((t-T[7])/(T[8]-T[7])));q.o.updateWorldMatrix(true,true);if(on){if(t>T[1])on('abre');if(t>T[5])on('deja');if(t>T[8]-.04)on('cierra')}
    this.s.t=t;this.at(t);obj.visible=t>T[3]+.03&&t<T[8]}
  end(){this.q=null;this.stop()}
}
