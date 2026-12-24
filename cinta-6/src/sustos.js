// The scares that are not her. Five in the whole game, once each. Four have something real behind them; the fifth is only footsteps.
// None in the first minutes, none after tape 3 (the battery has that one) and none while he hides: there he has to trust his ears.
import * as THREE from 'three';
const V=(x=0,y=0,z=0)=>new THREE.Vector3(x,y,z),PI=Math.PI,R=Math.random,cl=(x,a=0,b=1)=>Math.max(a,Math.min(b,x)),wrap=a=>Math.atan2(Math.sin(a),Math.cos(a));
const TV=V(-5.31,.735,-8.672),SEAT=[-3.98,.495,-8.40,.97],TURN=.97;
export class Sustos{
  constructor(g){this.g=g;const w=g.world,S=w.scene;
    this.chair=w.named.silla;
    this.arm=w.named.sillon;this.armr=this.arm.rotation.y;
    this.rat=w.make('street_rat');this.rat.scale.setScalar(2.1);S.add(this.rat);
    this.pots=['olla','sarten'].map(k=>{const o=w.named[k];return{o,p:o.position.clone(),r:o.rotation.clone()}});
    // static on the screen
    const n=128,d=new Uint8Array(n*n*4);for(let i=0;i<n*n;i++){const v=Math.pow(R(),1.6)*255;d[i*4]=v*.86;d[i*4+1]=v*.94;d[i*4+2]=v;d[i*4+3]=255}const t=this.nz=new THREE.DataTexture(d,n,n);t.wrapS=t.wrapT=THREE.RepeatWrapping;t.colorSpace=THREE.SRGBColorSpace;t.needsUpdate=true;
    this.crt=new THREE.Mesh(new THREE.PlaneGeometry(.345,.275),new THREE.MeshBasicMaterial({map:t,color:new THREE.Color(5,5,5)}));this.crt.position.copy(TV);S.add(this.crt);this.fl=0}
  hide(){this.rat.visible=false;this.crt.visible=false}
  /** as the save has it */
  reset(){this.hide();this.c=this.v=this.r=this.f=null;this.fl=0;this.q=this.qf=0;this.casa();this.sit(!!this.g.beat.s2);this.lie(!!this.g.beat.s3)}
  /** the armchair faced the television. Now it faces the door */
  sit(k){this.arm.rotation.y=k?TURN:this.armr}
  jolt(k,down=0){this.fl=Math.max(this.fl,k);this.dn=down}
  // ---------- the wheelchair
  casa(){this.c=null;this.g.vivo.home(this.g.vivo.silla)}
  silla(){const g=this.g,b=g.beat,q=g.vivo.silla;if(!b.t1||b.s1||g.dev.calm)return;b.s1=1;g.save();g.vivo.put(q,.24,-8.70,PI/2);q.hold=true;this.c={t:0,v:0,d:0};g.evT=25;for(const k of['casa','viento'])g.au.loop(k,k,0,{t:.05})}
  runSilla(dt){
    const g=this.g,w=g.world,c=this.c,o=this.chair,p=o.position,a=g.au;c.t+=dt;
    if(!c.go){if(Math.abs(w.doors.dorm.ang)<.62)return;c.go=c.t;a.play('silla',{pos:V(.6,.7,-8.7),vol:1.25,ref:2.4,rev:.8,free:1});this.jolt(1,.34);g.freeze=.45;g.vel.set(0,0,0)}
    const t=c.t-c.go,dx=g.pos.x-p.x,dz=g.pos.z-p.z,d=Math.hypot(dx,dz)||1;if(d<.60){g.pos.x+=dx/d*(.60-d);g.pos.z+=dz/d*(.60-d);w.collide(g.pos,.25)}
    if(t<1.7){p.x=.24+.60*Math.min(1,t/.11)-.05*Math.sin(Math.max(0,t-.11)*13)*Math.exp(-t*2.6);o.rotation.z=.0;o.rotation.x=-.05*Math.sin(t*15)*Math.exp(-t*3);return}
    // it rolls back on its own until the wall stops it; from then on it goes where he shoves it
    o.rotation.x=0;const q=g.vivo.silla;this.c=null;q.hold=false;q.v.set(-.95,0,0);g.beds();a.play('chirrido',{pos:p,vol:.7,ref:1.4})
  }
  // ---------- the television
  runTele(dt){
    const g=this.g,a=g.au,v=this.v,L=g.moon;v.t+=dt;
    if(!v.on){v.on=1;this.sit(true);v.s=a.play('tele',{pos:TV,vol:1.5,ref:2.6,roll:.8,rev:.7,free:1,rate:1});g.doll.position.set(SEAT[0],SEAT[1],SEAT[2]);g.doll.rotation.y=SEAT[3];L.position.set(-5.2,.95,-8.15);this.crt.visible=true;this.jolt(.7)}
    const k=(.72+.28*R())*(v.t<.10?2:1)*(R()<.05?.25:1);L.color.setHex(0xa9c4ff);L.intensity=9*k;this.nz.offset.set(R(),R());this.crt.material.color.setScalar(2.2*k);
    const f=Math.atan2(-(SEAT[0]-g.pos.x),-(SEAT[2]-g.pos.z));if(Math.abs(wrap(f-g.yaw))<.55)v.seen=(v.seen||0)+dt;
    if((v.seen>1.0&&v.t>1.8)||v.t>6.1){v.s.stop(.03);a.play('apaga',{pos:TV,vol:.9,ref:2});this.crt.visible=false;L.intensity=0;L.color.setHex(0x9fb8e8);L.position.set(.3,1.9,1.6);g.dollAt(2);g.glitch(.5);g.cc.cut();this.v=null;g.beds();g.evT=22}
  }
  // ---------- the footsteps: bare feet from the far end of the hallway, up to the door of the room he is in. They wait. Then they run
  pies(z0,z1){const g=this.g;g.beat.pies=1;g.save();this.f={t:0,w:1.2,z:z0,z0,z1,d:Math.sign(z1-z0),n:0,m:'come',tp:g.s.tapes};g.evT=30;g.vivo.wt=Math.max(g.vivo.wt,45);for(const k of['casa','viento'])g.au.loop(k,k,.05,{t:1.5})}
  runPies(dt){
    const g=this.g,f=this.f,p=g.pos,a=g.au,end=()=>{this.f=null;g.beds();g.evT=20};
    if(g.st.on||g.dark||g.live||g.dev.calm||g.s.tapes!==f.tp){if(f.m==='come')g.beat.pies=0;/* cut short before it got anywhere: it may come again */return end()}
    const step=(vol,rate)=>{const q=V(-.25+.12*(f.n%2?1:-1),.05,f.z),d=Math.hypot(q.x-p.x,q.z-p.z);a.play('pie'+f.n++%6,{pos:q,vol,rate,ref:2.6,rev:1,free:1,lp:Math.max(700,3000-190*d)})};
    if(f.m!=='run'&&(g.world.roomAt(p.x,p.z)==='pasillo'||Math.hypot(p.x+.25,p.z-f.z)<1.3)){f.m='run';f.w=.28;f.k=0}          // he comes out to look
    if((f.w-=dt)>0)return;
    if(f.m==='come'){f.z+=f.d*.95;if((f.z1-f.z)*f.d<=0){f.z=f.z1;f.m='wait'}step(.95,.86+.05*R());f.w=f.m==='wait'?2.7:.66+.10*R()+(f.n===7?.9:0)}
    else if(f.m==='wait'){f.m='run';f.k=0;f.w=1.5;g.glitch(.22);a.play('aliento',{pos:V(-.35,1.5,f.z),vol:.9,ref:1.5,rev:.6,free:1,lp:3200})}
    else{f.z-=f.d*1.25;f.k++;step(1.15,1.2+.08*R());f.w=.155+.02*R();if((f.z-f.z0)*f.d<=0||f.k>14)end()}
  }
  // ---------- the oven
  /** whether the rat is still in there */
  rata(){const g=this.g;return !(g.beat.s3||g.st.on||g.dev.calm)}
  horno(){const g=this.g,b=g.beat;b.s3=1;g.save();this.r={t:0,o:this.pots.map((q,i)=>({v:i?V(.35,.9,.9):V(-.55,1.5,1.35),w:i?V(4,1,7):V(6,2,-8)}))};g.freeze=1.0;g.vel.set(0,0,0);this.jolt(1);g.evT=25;
    g.au.play('rata',{pos:V(-2.05,1,-13.2),vol:1.1,ref:1.6,free:1});g.au.play('sartenes',{pos:V(-2.1,.8,-13.3),vol:1.15,ref:2.2,rev:.8,free:1});
    const f=V(-Math.sin(g.yaw),0,-Math.cos(g.yaw)),s=V(-f.z,0,f.x),e=g.eye,at=(k,h,y)=>V(e.x+f.x*k+s.x*h,y,e.z+f.z*k+s.z*h);this.r.way=[[0,V(-2.05,.50,-13.40)],[.20,at(.42,.05,e.y-.10)],[.30,at(.20,.20,e.y-.16)],[.62,at(-.25,.55,.0)],[1.05,V(-3.0,0,-12.35)],[1.75,V(-5.0,0,-12.35)],[2.5,V(-5.35,0,-10.6)],[2.9,V(-5.7,0,-9.9)]]}
  runHorno(dt){
    const r=this.r,W=r.way,o=this.rat;r.t+=dt;let i=0;while(i<W.length-2&&r.t>W[i+1][0])i++;const A=W[i],B=W[i+1],k=cl((r.t-A[0])/(B[0]-A[0]));o.visible=true;const p=V().lerpVectors(A[1],B[1],k);if(i===2)p.y+=.35*k*(1-k);if(i>2)p.y+=.025*Math.abs(Math.sin(r.t*26));
    const d=B[1].clone().sub(A[1]);o.position.copy(p);o.rotation.set(i<3?-Math.atan2(d.y,Math.hypot(d.x,d.z)):.15*Math.sin(r.t*26),Math.atan2(d.x,d.z)+(i>2?.18*Math.sin(r.t*22):0),i<3?.5*Math.sin(r.t*30):0,'YXZ');
    this.pots.forEach((q,n)=>{const s=r.o[n],b=q.o.position;if(s.done)return;if(n&&r.t<.12)return;s.v.y-=9.8*dt;b.addScaledVector(s.v,dt);if(b.z>-12.95)s.v.z*=-.2,b.z=-12.95;const fl=n?.03:.10;if(b.y<fl){b.y=fl;if(Math.abs(s.v.y)<.7){s.done=1;this.lie(true,n);return}s.v.y*=-.36;s.v.x*=.6;s.v.z*=.5;s.w.multiplyScalar(.55)}q.o.rotation.x+=s.w.x*dt;q.o.rotation.y+=s.w.y*dt;q.o.rotation.z+=s.w.z*dt});
    if(r.t>2.9){o.visible=false;this.r=null}
  }
  lie(on,n){this.pots.forEach((q,i)=>{if(n!=null&&n!==i)return;if(!on){q.o.position.copy(q.p);q.o.rotation.copy(q.r)}else if(i){q.o.position.set(-2.62,.006,-12.98);q.o.rotation.set(0,.9,0)}else{q.o.position.set(-2.5,.088,-12.78);q.o.rotation.set(PI/2-.05,0,1.1)}})}
  // ---------- the tapes were filmed before any of this
  clip(on,home){if(on){this.k={c:this.c};this.c=null;this.g.vivo.clip(true);this.lie(false);this.sit(false);if(this.r){this.r=null;this.rat.visible=false}}
    else{const k=this.k;this.sit(!!this.g.beat.s2);this.lie(!!this.g.beat.s3);this.g.vivo.clip(false,home);if(!home&&k)this.c=k.c}}
  // ---------- every frame of play, once the camera is in place
  step(dt){
    const g=this.g,b=g.beat,w=g.world,p=g.pos,free=!g.dev.calm&&!g.st.on&&!g.dark&&!g.live&&!g.final&&!g.hidden&&g.mode==='play';
    if(this.c)this.runSilla(dt);if(this.r)this.runHorno(dt);if(this.f)this.runPies(dt);
    if(b.t2&&!b.s2&&g.s.tapes===2&&free&&w.roomAt(p.x,p.z)==='salon'){this.q+=dt;if(this.q>1.2&&(Math.hypot(p.x+1.05,p.z+6.4)<.8||Math.hypot(p.x+2.6,p.z+9.2)<.85)){b.s2=1;g.save();this.v={t:0}}}
    if(!b.pies&&free&&!this.c&&!this.v&&!g.vivo.hum){const k=w.roomAt(p.x,p.z),A=b.s1&&g.s.tapes===1&&k==='salon',B=b.gate&&g.s.tapes===2&&k==='nina';this.qf=A||B?this.qf+dt:0;if(this.qf>2.5)A?this.pies(-17.5,-6.5):this.pies(-7.8,-18.8)}
    if(this.v)this.runTele(dt);
    if(b.t4&&!b.s4&&g.s.tapes===4&&free&&p.y<-1.15&&w.roomAt(p.x,p.z)==='escalera'&&Math.abs(w.doors.bodega.ang)>.3){b.s4=1;g.save();const d=w.doors.bodega,q=V(-5.5,.95,-14.15);d.speed=.75;w.setDoor('bodega',false);g.evT=24;for(const k of['casa','viento'])g.au.loop(k,k,.06,{t:.8});g.au.play('puerta_lenta',{pos:q,vol:1,ref:3,rev:.9,free:1});g.after(4.2,()=>{g.au.play('pestillo',{pos:q,vol:1,ref:3,rev:.9,free:1});g.after(3,()=>g.mode==='play'&&!g.live&&g.beds())})}
    // the hands holding the camera jump too
    if(this.fl>.004){const C=g.cam,k=this.fl;C.rotation.x+=.10*k*Math.cos((1-k)*9)-this.dn*Math.min(1,k*2.2);C.rotation.y+=.05*k*Math.sin(g.T*41);C.rotation.z+=.09*k*Math.sin(g.T*33+1);this.fl*=Math.exp(-dt*3.4);g.head.copy(C,false)}
  }
}
