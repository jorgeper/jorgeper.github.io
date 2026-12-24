// The three places where a tape is hidden, opened for real: the front of the clock, the lid of the desk, the door of the oven.
// The models are one piece, so the moving part is cut out of them here, by connected pieces.
import * as THREE from 'three';
import {patchProp,tex} from './mats.js';
const V=(x=0,y=0,z=0)=>new THREE.Vector3(x,y,z),PI=Math.PI,cl=(x,a=0,b=1)=>Math.max(a,Math.min(b,x)),wrap=a=>Math.atan2(Math.sin(a),Math.cos(a)),sm=t=>{t=cl(t);return t*t*(3-2*t)};
const Q={ // box tests are in the model's own metres; "piece" is the connected piece, "tri" one triangle
  reloj:{n:2,room:'salon',label:'Abrir el reloj',at:[0,1.0,.115],stand:[0,.98],hinge:[.176,0,.113],ax:'y',max:1.95,dur:2.3,snd:'abre_reloj',shut:'armario',edge:[-.340,1.04,.010],r:[-.15,-.15],let:.8,lead:.5,app:[0,.02,.20],tri:(a,b)=>a.x>-.1772&&b.x<.1772&&a.y>.4465&&b.y<1.4365&&a.z>.094&&b.z<.1165,piece:(a,b)=>a.x>.16&&b.x<.189&&a.z>.1&&b.z<.1215&&a.y>.5&&b.y<1.34,tape:[.02,.905,.03,1.22,0,.05]},
  pupitre:{n:3,room:'nina',label:'Levantar la tapa del pupitre',at:[0,.88,.1],stand:[0,.82],hinge:[0,.862,-.262],ax:'x',max:-1.22,dur:1.7,snd:'abre_tapa',up:.27,shut:'golpe1',edge:[-.08,.004,.528],r:[1.25,-1.2],let:.85,lead:.5,app:[0,.17,.12],piece:(a,b)=>a.y>.8565,tape:[.05,.7435,.02,0,.35,0]},
  horno:{n:4,room:'cocina',label:'Abrir el horno',at:[0,.60,.27],stand:[0,1.08],hinge:[0,.357,.262],ax:'x',max:1.48,dur:1.25,snd:'abre_horno',shut:'golpe1',edge:[-.06,.335,.058],r:[-1.3,.9],let:.9,lead:.5,app:[0,.03,.27],piece:(a,b)=>a.y>.35&&b.y<.728&&a.z>.2385,tape:[-.03,.555,.12,0,.25,0],duck:.44}};
export class Abrir{
  constructor(g){this.g=g;const w=g.world;this.q={};this.tapes={1:g.tape1};g.tape1.home=[g.tape1.parent,g.tape1.position.clone(),g.tape1.rotation.clone()];this.duck=0;
    const plank=patchProp(new THREE.MeshStandardMaterial({map:tex('madera_osc_diff',true),color:0x8a7a70,roughness:.85}));
    for(const k in Q){const d=Q[k],o=w.named[k],P=new THREE.Group();P.position.set(...d.hinge);const M=[];o.traverse(m=>{if(m.isMesh)M.push(m)});for(const m of M)this.cut(m,d,P);o.add(P);
      const T=w.make('cinta'),l=w.decal('et'+d.n,.062,.0195),t=d.tape;l.rotation.x=-PI/2;l.position.y=.0156;T.add(l);T.position.set(t[0],t[1],t[2]);T.rotation.set(t[3],t[4],t[5]);o.add(T);this.tapes[d.n]=T;T.home=[o,T.position.clone(),T.rotation.clone()];
      const box=(W,H,D,x,y,z,m,p=o)=>{const b=new THREE.Mesh(new THREE.BoxGeometry(W,H,D),m);b.position.set(x,y,z);b.receiveShadow=true;b.castShadow=true;p.add(b);return b};
      if(k==='reloj'){box(.346,.98,.006,0,.942,-.172,plank);for(const s of[-1,1])box(.006,.98,.262,s*.1715,.942,-.042,plank);box(.342,.018,.20,0,.86,-.03,plank);box(.350,.984,.008,-.176,.942,-.012,plank,P);
        // the pendulum, stopped
        const br=patchProp(new THREE.MeshStandardMaterial({color:0x8a6a2c,roughness:.42,metalness:.5})),rod=new THREE.Mesh(new THREE.CylinderGeometry(.004,.004,.36,8),br),bob=new THREE.Mesh(new THREE.CylinderGeometry(.052,.052,.014,28),br);rod.position.set(-.06,1.25,-.06);bob.rotation.x=PI/2;bob.position.set(-.06,1.075,-.06);for(const q of[rod,bob]){q.castShadow=q.receiveShadow=true;o.add(q)}}
      const a=o.localToWorld(V(...d.at)),s=o.localToWorld(V(d.stand[0],0,d.stand[1])),tp=o.localToWorld(V(t[0],t[1],t[2]));this.q[k]={...d,k,P,o,T,a,s,tp,open:false,t:0,fast:false,v:0}}
    this.box=null}
  /** moves the wanted triangles of mesh m into the group P */
  cut(m,d,P){const G=m.geometry,p=G.attributes.position,I=G.index?G.index.array:Uint32Array.from({length:p.count},(_,i)=>i),key=new Map(),id=new Int32Array(p.count);
    for(let i=0;i<p.count;i++){const s=[p.getX(i),p.getY(i),p.getZ(i)].map(v=>Math.round(v*1e4)).join();if(!key.has(s))key.set(s,key.size);id[i]=key.get(s)}
    const par=Int32Array.from({length:key.size},(_,i)=>i),f=x=>{while(par[x]!==x)x=par[x]=par[par[x]];return x};for(let i=0;i<I.length;i+=3){const a=f(id[I[i]]);par[f(id[I[i+1]])]=a;par[f(id[I[i+2]])]=a}
    const B=new Map(),v=V(),own=[];for(let i=0;i<I.length;i+=3){const r=f(id[I[i]]);let b=B.get(r);if(!b)B.set(r,b=new THREE.Box3());for(let j=0;j<3;j++)b.expandByPoint(v.fromBufferAttribute(p,I[i+j]))}
    const A=[],R=[],t=new THREE.Box3();for(let i=0;i<I.length;i+=3){const b=B.get(f(id[I[i]]));t.makeEmpty();for(let j=0;j<3;j++)t.expandByPoint(v.fromBufferAttribute(p,I[i+j]));(d.piece?.(b.min,b.max)||d.tri?.(t.min,t.max)?A:R).push(I[i],I[i+1],I[i+2])}
    if(!A.length)return;const geo=L=>{const g=new THREE.BufferGeometry();for(const k in G.attributes)g.setAttribute(k,G.attributes[k]);g.setIndex(L);const b=new THREE.Box3();for(const i of L)b.expandByPoint(v.fromBufferAttribute(p,i));g.boundingBox=b;g.boundingSphere=b.getBoundingSphere(new THREE.Sphere());return g};
    const n=new THREE.Mesh(geo(A),m.material);n.castShadow=n.receiveShadow=true;n.position.set(-P.position.x,-P.position.y,-P.position.z);P.add(n);if(R.length)m.geometry=geo(R);else m.visible=false}
  set(q,k){q.P.rotation[q.ax]=q.max*k}
  /** as the save has it: what he already emptied stays open */
  reset(){const n=this.g.s.tapes;this.act=null;this.duck=0;this.g.mano.end();for(const k in this.q){const q=this.q[k];q.open=n>=q.n;q.t=q.open?9:0;this.set(q,q.open?1:0)}for(const i in this.tapes){const T=this.tapes[i];if(T.home){T.home[0].add(T);T.position.copy(T.home[1]);T.rotation.copy(T.home[2])}T.visible=n<+i}}
  /** the tapes were filmed with everything shut */
  clip(on){for(const k in this.q){const q=this.q[k];this.set(q,on||!q.open?0:1);q.T.visible=!on&&this.g.s.tapes<q.n}}
  things(P,rm){const g=this.g,s=g.s;for(const k in this.q){const q=this.q[k];if(s.tapes!==q.n-1||rm!==q.room||(k==='horno'&&!g.beat.hide))continue;if(!q.open)P(q.a.x,q.a.y,q.a.z,q.label,()=>this.go(q),1.9);else if(q.t>=q.dur*.8)P(q.tp.x,q.tp.y,q.tp.z,'Coger la cinta '+q.n,()=>g.take(q.n),2.0)}}
  go(q){const g=this.g;q.open=true;q.t=-q.lead;q.fast=q.k==='horno'&&g.sus.rata();q.on=false;g.mano.open(q,q.fast);g.freeze=Math.max(g.freeze,q.fast?q.lead:q.dur+q.lead+.25);g.vel.set(0,0,0);g.zoomT=0;if(!q.fast)this.act=q}
  /** the tape comes to his hand */
  grab(n){const T=this.tapes[n],m=this.g.mano;if(!T)return;this.g.world.scene.attach(T);m.pick(T,()=>{T.visible=false},true,null,Object.values(this.q).find(q=>q.n===n)?.up)}
  step(dt){const g=this.g;
    for(const k in this.q){const q=this.q[k];if(!q.open||q.t>9)continue;q.t+=dt;if(q.t<0)continue;if(!q.on){q.on=true;if(q.fast)g.sus.horno();g.au.play(q.snd,{pos:q.a,vol:q.fast?.5:.8,ref:1.3,rev:.5,rate:q.fast?1.6:1})}const d=q.fast?.17:q.dur,x=q.t/d;let y;
      if(k==='horno')y=x<1?x*x:1-.075*Math.abs(Math.sin((x-1)*(q.fast?.9:5)))*Math.exp(-(x-1)*(q.fast?.35:2.4));
      else if(k==='reloj')y=sm(x)*.93+.07*sm(x*1.6)-.012*Math.sin(x*23)*(x<1?Math.sin(x*PI):0);      // old hinges catch
      else y=sm(x);
      this.set(q,y);}
    const q=this.act;if(q){const e=g.eye,k=Math.min(1,dt*3.2),dx=q.tp.x-e.x,dy=q.tp.y-e.y,dz=q.tp.z-e.z;g.yaw+=wrap(Math.atan2(-dx,-dz)-g.yaw)*k;g.pitch+=(Math.atan2(dy,Math.hypot(dx,dz))-g.pitch)*k;const f=g.nav.free(q.s.x,q.s.z,.27);g.pos.x+=(f[0]-g.pos.x)*k*.8;g.pos.z+=(f[1]-g.pos.z)*k*.8;if(q.t>q.dur+.2)this.act=null}
    // down on his haunches in front of the oven
    const h=this.q.horno,low=h.open&&(g.s.tapes===3||g.mano.held)&&(!h.fast||h.t>1.3)&&Math.hypot(h.a.x-g.pos.x,h.a.z-g.pos.z)<1.75;this.duck+=((low?h.duck:0)-this.duck)*Math.min(1,dt*3);
    g.mano.step(dt)}
}
