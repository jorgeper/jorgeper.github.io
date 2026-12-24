// What she does when nothing is scripted. She follows the camera, not the person: switched off and hidden, you are furniture.
import * as THREE from 'three';
const V=(x=0,y=0,z=0)=>new THREE.Vector3(x,y,z),R=Math.random,pick=a=>a[Math.floor(R()*a.length)];
const LAIRS=[[-1.6,-13.2],[-4.8,-5.2],[4.6,-7.2],[0,-20.2],[0,-4.6],[3.2,-19.4],[-5.5,-16.8],[-4.9,-10.2]];
export class Stalker{
  constructor(g){this.g=g;this.c=g.cre;this.mode='off';this.path=null;this.aware=0;this.t=0;this.next=60;this.prox=0;this.stepN=0;
    this.c.onStep=(p,i)=>{if(!this.voice)return;const run=this.speed>1.7,v=(i>1?.35:.85)*(run?1.25:1);this.g.au.play('pie'+Math.floor(R()*6),{pos:V(p.x,p.y+.05,p.z),vol:v,ref:1.5,roll:1.1,rev:.55});if(R()<.16&&!run)this.g.au.play('arrastre'+Math.floor(R()*3),{pos:p,vol:.4,ref:1.3,delay:.1});if(R()<.13)this.g.au.play('nudillo'+Math.floor(R()*4),{pos:V(p.x,p.y+1.3,p.z),vol:.5,ref:1.4,delay:.15})}}
  get on(){return this.mode!=='off'}
  get dist(){const p=this.g.pos;return Math.hypot(p.x-this.c.pos.x,p.z-this.c.pos.z)}
  floor(x,z){return this.g.world.floorY(x,z)}
  off(){this.mode='off';this.path=null;this.speed=0;this.voice=false;this.c.vis=false;this.c.root.visible=false;this.g.au.unloop('resp',.5);this.aware=0}
  place(x,z,yaw,p={}){this.c.p={hunch:.45,tilt:.55,arms:0,crawl:0,lean:0,reach:0,look:1,hand:null,...p};this.c.reset(V(x,this.floor(x,z),z),yaw);this.c.speed=0;this.c.jaw=0;this.c.kill=false;this.c.rev=this.c.spec=null;this.c.blind=false;this.c.vis=true;this.c.hold=0;this.voice=true;this.speed=0}
  breathe(v=.8){this.g.au.loop('resp','respira',v,{pos:this.c.head,ref:.9,roll:1.5,rev:.35})}
  go(x,z,speed){const c=this.c.pos;this.path=this.g.nav.path(c.x,c.z,x,z);this.pi=1;this.speed=speed;return !!this.path}
  /** come from somewhere out of sight */
  visit(){
    const g=this.g,p=g.pos,o=[];for(const[x,z]of LAIRS){const d=Math.hypot(x-p.x,z-p.z);if(d<5||(z<-18.7)!==(p.y<-1.5)&&p.y<-1.5)continue;if(g.nav.los(x,z,p.x,p.z))continue;const q=g.nav.path(x,z,p.x,p.z);if(q&&q.len>7&&q.len<30)o.push([x,z,q.len])}
    if(!o.length)return false;o.sort((a,b)=>a[2]-b[2]);const[x,z]=o[Math.floor(R()*Math.min(3,o.length))];this.place(x,z,0);this.breathe();this.mode='come';this.aware=0;this.t=0;this.rep=0;this.count=(this.count||0)+1;g.au.play(R()<.5?'puerta_lenta':'crujido'+Math.floor(R()*6),{pos:V(x,1,z),vol:.8,ref:2});return true
  }
  move(dt){
    if(!this.path)return true;const c=this.c,P=this.path;if(this.pi>=P.length){this.path=null;this.c.speed=0;return true}
    let [x,z]=P[this.pi];let dx=x-c.pos.x,dz=z-c.pos.z,d=Math.hypot(dx,dz);if(d<.10){this.pi++;return this.move(0)}
    // doors in the way
    const D=this.g.world.doors;for(const k in D){const q=D[k];if(q.locked||k[0]==='p'||Math.abs(q.ang)>.8)continue;const cx=q.pivot.position.x+Math.cos(q.pivot.rotation.y)*q.w*.5,cz=q.pivot.position.z-Math.sin(q.pivot.rotation.y)*q.w*.5;if(Math.hypot(cx-c.pos.x,cz-c.pos.z)<1.0&&Math.abs(q.target)<.1){this.g.door(k,true,this.speed>2?5:1.3,this.speed>2);if(this.speed<2)this.wait=.9}}
    if(this.wait>0){this.wait-=dt;c.speed=0;return false}
    const want=Math.atan2(dx,dz);let a=want-c.yaw;a=Math.atan2(Math.sin(a),Math.cos(a));c.yaw+=a*Math.min(1,dt*(this.speed>2?10:5));
    let sp=this.speed;if(c.pos.y<-.1&&c.pos.y>-2.9)sp*=.75;sp*=Math.max(.25,1-Math.abs(a)*.6);c.speed=sp;const m=Math.min(d,sp*dt);c.pos.x+=dx/d*m;c.pos.z+=dz/d*m;c.pos.y=this.floor(c.pos.x,c.pos.z);return false;
  }
  see(){const g=this.g,c=this.c.pos,p=g.pos;return Math.abs(c.y-p.y)<1.2&&g.nav.los(c.x,c.z,p.x,p.z)}
  update(dt){
    const g=this.g,c=this.c;if(this.mode==='off'){this.prox+=(0-this.prox)*Math.min(1,dt*1.5);return}
    this.t+=dt;const p=g.pos,d=this.dist,cam=g.camOn;let arrived=true;
    if(this.mode!=='script')arrived=this.move(dt);
    const sees=this.see();
    // --- noticing the camera
    if(['come','search','leave','listen'].includes(this.mode)){
      let k=0;if(g.hidden){if(cam&&d<4.5)k=.28*(g.nv?1.4:1)}else if(sees){if(cam&&d<(g.nv?8.5:5.5))k=(g.nv?.55:.38)*(d<3?1.8:1);else if(!cam&&d<1.7)k=.45}
      this.aware=Math.max(0,Math.min(1,this.aware+(k?k/(1+.5*(g.mercy||0)):-.25)*dt));
      if(!g.hidden&&d<.75)this.aware=1;
      if(this.aware>=1){if(g.hidden){if(d<1.9){g.caught();return}if(!this.pull){this.pull=1;const f=g.hidden.lean;this.go(f[0],f[1],2.7);this.mode='pull'}}else this.chase()}
    }
    switch(this.mode){
      case'come':if(arrived||(this.t%1.2<dt&&(cam||this.rep++<1))){const q=g.hidden?g.hidden.lean:[p.x,p.z];if(arrived&&(g.hidden||!cam||d<2.2)){this.mode='search';this.t=0;this.plan()}else if(!this.go(q[0],q[1],1.05)){this.leave()}}break;
      case'search':if(arrived){this.c.speed=0;if((this.pause-=dt)<=0){if(!this.spots.length)this.leave();else{const s=this.spots.shift();this.go(s[0],s[1],s[3]||.85);this.pause=s[2];this.near=s[4]}}else if(this.near&&!this.did){this.did=1;const h=g.hidden;if(h){c.p.lean=R()<.5?1:-1;const l=V(h.cam[0],h.cam[1],h.cam[2]);c.yaw=Math.atan2(l.x-c.pos.x,l.z-c.pos.z);g.au.play('olfatea',{pos:c.head,vol:.9,ref:.8});if(R()<.8)g.au.play('rasca'+(R()<.5?0:1),{pos:l,vol:.55,ref:.6,delay:1.6});g.au.play('boca'+Math.floor(R()*4),{pos:c.head,vol:.6,ref:.7,delay:3.1})}}}else{this.did=0;c.p.lean*=.98}break;
      case'leave':if(arrived||(d>6.5&&!sees&&this.t>3)){this.off();this.next=g.beat.t4?34+R()*30:48+R()*40;g.onLeft?.()}break;
      case'pull':if(arrived||d<1.7)g.caught();break;
      case'chase':{const q=g.hidden&&this.lost?g.hidden.lean:[p.x,p.z];if((this.rt=(this.rt||0)-dt)<=0||arrived){this.rt=.22;if(!this.go(q[0],q[1],this.csp)){this.rt=.6}}c.p.crawl+=((this.csp>2.2?1:0)-c.p.crawl)*Math.min(1,dt*2.5);c.jaw+=(.55-c.jaw)*Math.min(1,dt*2);
        if(g.hidden){if(cam&&(d<3.4)){g.caught();return}if(!cam&&!this.lost){this.lost=1;this.csp=1.3}if(this.lost&&d<1.5){this.mode='search';this.t=0;c.p.crawl=0;c.jaw=0;this.aware=0;this.lost=0;this.plan(true)}}
        else{this.lost=0;if(!this.final){this.ct=(this.ct||0)+dt;/* slower than he can run, until he has had time to think */this.csp=Math.min(this.ct<9+4*(g.mercy||0)?2.35:2.8,this.csp+dt*.3)}if(d<.70&&Math.abs(c.pos.y-p.y)<1.3){if(this.final&&g.swipe())break;g.caught();return}if(!this.final&&!sees&&!cam&&d>5){this.mode='come';this.aware=0;c.p.crawl=0;c.jaw=0}}}break;
    }
    if(this.on){c.update(dt,g.eye);this.warn(dt,d)}
  }
  warn(dt,d){const g=this.g,c=this.c,dy=Math.abs(c.pos.y-g.pos.y);let q=Math.max(0,1-Math.max(0,d-.8)/7.5);if(dy>1.5)q*=.25;else if(!this.see())q*=.72;this.prox+=(q-this.prox)*Math.min(1,dt*3.5);g.au.loops.resp?.move(c.head)}
  plan(first){const g=this.g,h=g.hidden,p=g.pos;this.spots=[];this.pause=first?1.2:.8;this.near=first&&h;this.did=0;this.pull=0;const rm=g.world.L.rooms[g.world.roomAt(p.x,p.z)]||null;const rnd=()=>{if(!rm)return[p.x,p.z];for(let i=0;i<30;i++){const x=rm.x[0]+R()*(rm.x[1]-rm.x[0]),z=rm.z[0]+R()*(rm.z[1]-rm.z[0]);if(g.world.dist(x,z)>.28&&Math.hypot(x-p.x,z-p.z)>1.3)return[x,z]}return[p.x,p.z]};
    const a=rnd(),b=rnd();this.spots.push([...a,1.4]);if(h)this.spots.push([h.lean[0],h.lean[1],5.2,.65,1]);this.spots.push([...b,1.8]);if(R()<.5&&h)this.spots.push([h.lean[0],h.lean[1],2.4,.8,1])}
  leave(){this.c.p.lean=0;this.c.p.crawl=0;this.c.jaw=0;const p=this.g.pos;const o=LAIRS.map(l=>[l,Math.hypot(l[0]-p.x,l[1]-p.z)]).filter(q=>q[1]>5&&!this.g.nav.los(q[0][0],q[0][1],p.x,p.z)).sort((a,b)=>a[1]-b[1]);this.mode='leave';this.t=0;for(const[l]of o)if(this.go(l[0],l[1],1.15))return;this.off();this.next=50}
  chase(){if(this.mode==='chase')return;this.mode='chase';this.csp=1.5;this.ct=0;this.rt=0;this.lost=0;const g=this.g;g.au.play('aviso',{pos:this.c.head,vol:1,ref:3});g.glitch(.5)}
}
