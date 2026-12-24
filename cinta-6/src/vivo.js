// Now and then, a sound nobody made. And the wheelchair, which rolls when he walks into it so that it never shuts him in a room.
import * as THREE from 'three';
const V=(x=0,y=0,z=0)=>new THREE.Vector3(x,y,z),PI=Math.PI,R=Math.random,cl=(x,a=0,b=1)=>Math.max(a,Math.min(b,x)),wrap=a=>Math.atan2(Math.sin(a),Math.cos(a)),pick=a=>a[Math.floor(R()*a.length)];
const DECK=['toc','pomo','pasos','silla','eco','caja','tarareo','aliento','lamento'];      // in this order, once each
const LATER=['eco','pasos','toc','silla','lamento'];                                        // afterwards, rarely
const BOX=V(2.12,.12,-16.45),SEATS=[[-3.9,-5.72],[-4.95,-6.75],[-2.65,-11.2],[.46,-6.3],[1.63,-7.48]];
export class Vivo{
  constructor(g){
    this.g=g;const w=g.world;
    this.B=w.movable.map(o=>{const ch=o.pr.m[0]==='w';return{o,wheel:ch,r:ch?.34:.21,f:ch?.85:5.5,v:V(),w:0,d:0,sn:0,jam:0,h:{p:o.position.clone(),r:o.rotation.y,room:o.pr.room}}});this.silla=this.B.find(b=>b.wheel);
  }
  reset(){for(const b of this.B)this.home(b);this.wt=28+R()*18;this.walkT=0;this.hum=null}
  home(b){this.put(b,b.h.p.x,b.h.p.z,b.h.r);b.o.position.y=b.h.p.y;b.hold=false;b.v.set(0,0,0);b.w=b.jam=0}
  put(b,x,z,r){const w=this.g.world,o=b.o;o.position.set(x,w.floorY(x,z),z);o.rotation.set(0,r,0);this.room(b)}
  room(b){const w=this.g.world,p=b.o.position,k=w.roomAt(p.x,p.z),q=w.rooms[k]||w.scene;if(b.o.parent!==q)q.add(b.o)}
  /** the tapes were filmed before he moved anything */
  clip(on,silla){if(on){this.k=this.B.map(b=>[b.o.position.x,b.o.position.z,b.o.rotation.y,b.hold]);for(const b of this.B)this.home(b);this.hum?.h.stop(.05);this.hum=null}else{this.B.forEach((b,i)=>{const q=this.k[i];if(b.wheel&&silla)return;this.put(b,q[0],q[1],q[2]);b.hold=q[3]})}}
  scrape(b,k){this.g.au.play('chirrido',{pos:b.o.position,vol:cl(.25+k*.55,.2,.9),ref:1.4,rev:.6});b.sn=b.wheel?.8:.38}
  // ---------- pushing
  ok(b,x,z,x0,z0){const w=this.g.world,d=w.dist(x,z);if(d<b.r&&d<w.dist(x0,z0)-1e-4)return false;if(w.floorY(x,z)!==w.floorY(x0,z0))return false;const q=this.q||(this.q=V());q.set(x,0,z);if(d>.07){w.collide(q,.06);if(Math.hypot(q.x-x,q.z-z)>1e-4)return false}return true}
  move(b,dx,dz){const p=b.o.position,x=p.x,z=p.z;if(this.ok(b,x+dx,z+dz,x,z)){p.x+=dx;p.z+=dz}else if(this.ok(b,x+dx,z,x,z))p.x+=dx;else if(this.ok(b,x,z+dz,x,z))p.z+=dz;return Math.hypot(p.x-x,p.z-z)}
  hit(b,q,v,r){const p=b.o.position,dx=p.x-q.x,dz=p.z-q.z,d=Math.hypot(dx,dz)||1e-4,min=r+b.r;if(d>=min||Math.abs(q.y-p.y)>1)return 0;const nx=dx/d,nz=dz/d,vn=v.x*nx+v.z*nz,cur=b.v.x*nx+b.v.z*nz;if(vn>cur&&vn>.05){b.v.x+=nx*(vn-cur);b.v.z+=nz*(vn-cur);b.w+=cl((v.x*nz-v.z*nx)*1.6,-2,2)*.12}this.move(b,nx*(min-d)*.9,nz*(min-d)*.9);return min-Math.hypot(p.x-q.x,p.z-q.z)}
  bodies(dt){
    const g=this.g,H=g.st.on&&g.st.mode!=='script'?g.cre:null;
    for(const b of this.B){if(b.hold)continue;const p=b.o.position,x=p.x,z=p.z,sp0=Math.hypot(b.v.x,b.v.z);if(sp0<.01&&Math.hypot(g.pos.x-x,g.pos.z-z)>1&&(!H||Math.hypot(H.pos.x-x,H.pos.z-z)>1))continue;
      const doll=g.doll.position,on=Math.hypot(doll.x-x,doll.z-z)<.3&&doll.y>p.y+.2&&doll.y<p.y+.8;
      if(!g.hidden){const pen=this.hit(b,g.pos,g.vel,.22);if(pen>.01){b.jam+=dt;/* if it is wedged he squeezes past: a chair can never shut him in */if(b.jam<.8){const dx=g.pos.x-p.x,dz=g.pos.z-p.z,d=Math.hypot(dx,dz)||1;g.pos.x+=dx/d*pen;g.pos.z+=dz/d*pen;g.world.collide(g.pos,.25)}}else b.jam=Math.max(0,b.jam-dt*.6);if(pen>-.05)g.vel.multiplyScalar(Math.max(0,1-dt*(b.wheel?1.2:2.6)))}
      if(H)this.hit(b,H.pos,V(Math.sin(H.yaw)*H.speed,0,Math.cos(H.yaw)*H.speed),.2);
      const want=Math.hypot(b.v.x,b.v.z)*dt,m=this.move(b,b.v.x*dt,b.v.z*dt);if(want>.004&&m<want*.3){if(b.wheel&&want/dt>.3)g.au.play('golpe2',{pos:p,vol:.35,ref:1.4});b.v.multiplyScalar(.1)}
      for(const c of this.B)if(c!==b&&!c.hold)this.hit(c,p,b.v,b.r);
      const k=Math.exp(-dt*b.f);b.v.multiplyScalar(k);b.w*=Math.exp(-dt*5);const mv=Math.hypot(p.x-x,p.z-z);if(b.wheel&&mv>1e-4&&Math.hypot(g.pos.x-p.x,g.pos.z-p.z)<1)b.o.rotation.y+=cl(wrap(g.yaw+PI-b.o.rotation.y),-1,1)*mv*.5;else b.o.rotation.y+=b.w*dt;
      if(on){doll.x+=p.x-x;doll.z+=p.z-z}b.sn-=dt;if(mv/Math.max(dt,.001)>.25&&b.sn<=0)this.scrape(b,mv/dt*.5);if(mv>1e-5)this.room(b)}
  }
  step(dt){
    const g=this.g;this.bodies(dt);
    this.odd(dt)
  }
  // ---------- sounds nobody made. Never while she is about, never while he hides: there he has to trust his ears.
  odd(dt){
    const g=this.g,a=g.au,b=g.beat,s=g.s,p=g.pos,moving=Math.hypot(g.vel.x,g.vel.z)>.6;
    if(this.hum){const q=this.hum.q;if(Math.hypot(q.x-p.x,q.z-p.z)<3.8||g.st.on||g.hidden||(this.hum.t-=dt)<0){this.hum.h.stop(.06);this.hum=null}}
    if(!b.t1||g.dev.calm||g.st.on||g.dark||g.live||g.final||g.hidden||g.mode!=='play'||g.sus.c||g.sus.v||g.sus.r||g.sus.f||!g.camOn||(s.tapes===3&&!b.hide)){this.wt=Math.max(this.wt,14);return}
    this.walkT=moving?this.walkT+dt:this.walkT;
    if((this.wt-=dt)>0){if(!moving)this.walkT=0;return}
    s.odd??=[];let k=DECK.find(x=>!s.odd.includes(x)&&(b.t2||DECK.indexOf(x)<4)&&(b.hide||DECK.indexOf(x)<7));const again=!k;if(!k){if(s.odd.length<DECK.length){this.wt=10;return}k=this.nx??=pick(LATER)}
    if(k==='eco'&&(moving||this.walkT<2.5)){if(!moving)this.walkT=0;return}
    if(this.do(k)){this.nx=null;if(!again)s.odd.push(k);this.wt=again?110+R()*80:52+R()*38;g.evT=Math.max(g.evT,12);this.last=k}else this.wt=5}
  do(k){
    const g=this.g,a=g.au,p=g.pos,w=g.world,y=p.y,bk=V(Math.sin(g.yaw),0,Math.cos(g.yaw)),rt=V(Math.cos(g.yaw),0,-Math.sin(g.yaw)),at=(d,s=0,h=0)=>V(p.x+bk.x*d+rt.x*s,y+h,p.z+bk.z*d+rt.z*s),cellar=y<-1;
    if(k==='toc'){const q=at(3.6,1.6,1.2),n=at(1.5,.9,1.3);for(let i=0;i<3;i++){a.play('toc',{pos:q,vol:.8,ref:2,rev:.7,delay:i*.52,free:1,lp:1500});a.play('toc',{pos:n,vol:.75,ref:1.6,rev:.5,delay:5.2+i*.52,free:1,lp:2600})}return 1}
    if(k==='pomo'){let b=null,m=9;for(const id of['dorm','salon','nina','bodega']){const D=w.doors[id];if(Math.abs(D.ang)>.1)continue;const c=D.pivot.rotation.y,q=V(D.pivot.position.x+Math.cos(c)*D.w*.85,1.05,D.pivot.position.z-Math.sin(c)*D.w*.85),d=Math.hypot(q.x-p.x,q.z-p.z);if(d<m&&d>1.4){m=d;b=q}}if(cellar)return 0;if(!b)b=V(0,1.1,.05);for(const[t,v]of[[0,.6],[.9,.75],[1.25,.9]])a.play('cerrada',{pos:b,vol:v,ref:2.2,rev:.8,delay:t,rate:.9});return 1}
    if(k==='pasos'){const s=R()<.5?1:-1;for(let i=0;i<9;i++)a.play('pie'+(i%6),{pos:V(p.x+rt.x*s*(3.2-i*.8)+bk.x*(1.5-i*.35),y+3,p.z+rt.z*s*(3.2-i*.8)+bk.z*(1.5-i*.35)),vol:.95,ref:2.6,rev:.5,delay:i*.19+(i>6?.08:0),rate:1.32+R()*.08,lp:850,free:1});return 1}
    if(k==='silla'){const rm=w.roomAt(p.x,p.z),q=SEATS.map(c=>[c,Math.hypot(c[0]-p.x,c[1]-p.z)]).filter(c=>c[1]>2.4&&c[1]<9&&w.roomAt(...c[0])!==rm).sort((a,b)=>a[1]-b[1])[0];if(!q||cellar)return 0;a.play('roce_largo',{pos:V(q[0][0],.1,q[0][1]),vol:1,ref:2.4,rev:.8});return 1}
    if(k==='eco'){for(const[i,t]of[[0,.16],[1,.72]])a.play((cellar?'tierra':'paso')+(1+i*2),{pos:at(1.9-i*.35,.15,.05),vol:.42,ref:1.6,rev:.45,delay:t,free:1});return 1}
    if(k==='caja'){if(cellar||Math.hypot(BOX.x-p.x,BOX.z-p.z)<4)return 0;a.play('nana_rota',{pos:V(BOX.x,.3,BOX.z),vol:1,ref:5,rev:1,free:1,lp:2400});return 1}
    if(k==='tarareo'){const S=[[3.6,-7.4],[-3.6,-6.6],[-3.8,-11.6],[2.6,-18.4],[0,-1.8]].map(q=>[q,Math.hypot(q[0]-p.x,q[1]-p.z)]).filter(q=>q[1]>5&&q[1]<13).sort((a,b)=>a[1]-b[1])[0];if(!S||cellar)return 0;const q=V(S[0][0],1.1,S[0][1]);this.hum={q,t:9,h:a.play('tarareo',{pos:q,vol:.9,ref:3.6,rev:1})};return 1}
    if(k==='aliento'){a.play('aliento',{pos:at(.28,(R()<.5?-1:1)*.34,1.55),vol:.5,ref:.6,rev:.1,free:1});return 1}
    if(k==='lamento'){if(cellar)return 0;a.play('lamento',{pos:V(-4.5,-3,-21),vol:1,ref:9,rev:1,free:1,lp:900});return 1}
    return 0}
}
