// Everything heard. Positional sources go through HRTF; walls and floors muffle them; each room has its own tail.
const V0={x:0,y:0,z:0};
export class Audio{
  constructor(){this.buf={};this.loops={};this.vol=.9;this.live=new Set();this.occ=()=>({lp:20000,g:1});this.inside=0}
  async load(onp=()=>{}){
    this.list=await fetch('assets/snd/lista.json').then(r=>r.json());const AC=window.AudioContext||window.webkitAudioContext;const c=this.c=new AC({latencyHint:'interactive'});
    const k=Object.keys(this.list);let n=0;await Promise.all(k.map(async f=>{const b=await fetch(`assets/snd/${f}.mp3`).then(r=>r.arrayBuffer());this.buf[f]=await c.decodeAudioData(b);onp(++n/k.length)}));
    const G=(v,to)=>{const g=c.createGain();g.gain.value=v;g.connect(to);return g};
    this.lim=c.createDynamicsCompressor();this.lim.threshold.value=-7;this.lim.ratio.value=14;this.lim.attack.value=.002;this.lim.release.value=.18;this.lim.connect(c.destination);
    this.master=G(this.vol,this.lim);this.world=G(1,this.master);
    // the world as heard on a tape: thin, boxed in, a little crushed
    const hp=c.createBiquadFilter();hp.type='highpass';hp.frequency.value=320;const lp=c.createBiquadFilter();lp.type='lowpass';lp.frequency.value=3300;const pk=c.createBiquadFilter();pk.type='peaking';pk.frequency.value=1400;pk.gain.value=6;const sh=c.createWaveShaper();sh.curve=Float32Array.from({length:513},(_,i)=>Math.tanh((i/256-1)*2.2));hp.connect(lp).connect(pk).connect(sh);sh.connect(G(.75,this.master));this.tape=hp;
    // hiding: wood or cloth between the ears and the room
    this.muf=c.createBiquadFilter();this.muf.type='lowpass';this.muf.frequency.value=20000;this.muf.connect(this.world);this.dry=G(1,this.muf);
    this.revs={};this.rin=G(1,c.createGain());for(const[id,d,lpf,g]of[['sala',1.0,3200,.55],['pasillo',1.7,3600,.75],['bodega',2.9,2100,1.0]]){const cv=c.createConvolver();cv.buffer=this.ir(d,lpf);const i=c.createGain();i.gain.value=0;this.rin.connect(i);i.connect(cv);cv.connect(G(g,this.muf));this.revs[id]=i}
    this.room('sala');
  }
  ir(d,lpf){const c=this.c,n=Math.floor(c.sampleRate*d),b=c.createBuffer(2,n,c.sampleRate);for(let ch=0;ch<2;ch++){const x=b.getChannelData(ch);let y=0;for(let i=0;i<n;i++){const t=i/n;const k=Math.exp(-2*Math.PI*lpf*(1-.75*t)/c.sampleRate);y=y*k+(1-k)*(Math.random()*2-1);x[i]=y*Math.pow(10,-3*t)*(t<.012?t/.012:1)}for(let e=0;e<9;e++){const i=Math.floor(c.sampleRate*(.006+.045*Math.random()));x[i]+=(Math.random()<.5?-1:1)*.35/(1+e*.5)}}return b}
  room(k){if(this.cur===k)return;this.cur=k;const t=this.c.currentTime;for(const r in this.revs)this.revs[r].gain.setTargetAtTime(r===k?1:0,t,.25)}
  start(){return this.c.resume()}
  setVol(v){this.vol=v;this.master?.gain.setTargetAtTime(v,this.c.currentTime,.05)}
  muffle(on){this.muf.frequency.setTargetAtTime(on?2900:20000,this.c.currentTime,.12)}
  ear(p,f,u){const l=this.c.listener;this.p=p;if(l.positionX){const t=this.c.currentTime;for(const[a,v]of[['positionX',p.x],['positionY',p.y],['positionZ',p.z],['forwardX',f.x],['forwardY',f.y],['forwardZ',f.z],['upX',u.x],['upY',u.y],['upZ',u.z]])l[a].setTargetAtTime(v,t,.012)}else{l.setPosition(p.x,p.y,p.z);l.setOrientation(f.x,f.y,f.z,u.x,u.y,u.z)}}
  /** o: pos, vol, rate, delay, rev, ref, tape, loop, lp */
  play(name,o={}){
    const c=this.c,b=this.buf[name];if(!b||(this.calm&&/^(caza|grito|aviso|respingo|panico|nudillo|boca|olfatea|respira|rasca|jadeo|tension|lamento|tarareo|aliento|tele|silla|sartenes|rata|nana_rota)/.test(name)))return{stop(){},set(){},move(){},rate(){}};const L=this.list[name].loop||o.loop;const s=c.createBufferSource();s.buffer=b;s.playbackRate.value=o.rate??(L?1:.95+Math.random()*.1);
    const g=c.createGain(),f=c.createBiquadFilter();f.type='lowpass';f.frequency.value=o.lp||20000;const v=o.vol??1;g.gain.value=L?0:v;s.connect(f);f.connect(g);const h={s,g,f,v,name,pos:o.pos?{...{x:o.pos.x,y:o.pos.y,z:o.pos.z}}:null,o};
    const out=o.tape?this.tape:this.dry;
    if(o.pos){const p=h.pan=c.createPanner();p.panningModel='HRTF';p.distanceModel='inverse';p.refDistance=o.ref??1.1;p.rolloffFactor=o.roll??1.35;p.maxDistance=60;const og=h.og=c.createGain();this.put(h,true);g.connect(p);p.connect(og);og.connect(out);if(!o.tape){const r=c.createGain();r.gain.value=(o.rev??.5);g.connect(r);h.rg=r;const rf=c.createBiquadFilter();rf.type='lowpass';rf.frequency.value=2600;r.connect(rf);rf.connect(this.rin);h.rv=o.rev??.5;this.put(h,true)}}
    else{g.connect(out);if(o.rev&&!o.tape){const r=c.createGain();r.gain.value=o.rev;g.connect(r);r.connect(this.rin)}}
    if(L){s.loop=true;s.loopStart=.25;s.loopEnd=b.duration-.25;if(this.list[name].loop){s.loopStart=.27;s.loopEnd=.27+this.list[name].d-.5}s.start(c.currentTime,s.loopStart+Math.random()*2);g.gain.setTargetAtTime(v,c.currentTime,.4)}else s.start(c.currentTime+(o.delay||0),o.from||0);
    this.live.add(h);s.onended=()=>this.live.delete(h);
    h.stop=(t=.08)=>{try{g.gain.cancelScheduledValues(c.currentTime);g.gain.setTargetAtTime(0,c.currentTime,t/3+.004);s.stop(c.currentTime+t+.05)}catch(e){}};h.set=(v,t=.15)=>{h.v=v;g.gain.setTargetAtTime(v,c.currentTime,t)};h.rate=(r,t=.1)=>s.playbackRate.setTargetAtTime(r,c.currentTime,t);h.move=p=>{h.pos.x=p.x;h.pos.y=p.y;h.pos.z=p.z;this.put(h)};return h;
  }
  put(h,now){const c=this.c,p=h.pan,q=h.pos,t=c.currentTime;const k=h.o.free?{lp:20000,g:1}:this.occ(q);const S=(a,v)=>{now?a.value=v:a.setTargetAtTime(v,t,.05)};if(p.positionX){S(p.positionX,q.x);S(p.positionY,q.y);S(p.positionZ,q.z)}else p.setPosition(q.x,q.y,q.z);S(h.f.frequency,Math.min(h.o.lp||20000,k.lp));S(h.og.gain,k.g);if(h.rg){const d=this.p?Math.hypot(q.x-this.p.x,q.y-this.p.y,q.z-this.p.z):1;S(h.rg.gain,h.rv*k.g*1.5/(2+d))}}
  loop(id,name,vol,o={}){const l=this.loops[id];if(l){l.set(vol,o.t??.25);return l}if(vol<=.0005)return null;return this.loops[id]=this.play(name,{...o,vol,loop:true})}
  unloop(id,t=.3){this.loops[id]?.stop(t);delete this.loops[id]}
  silence(t=.05){for(const h of[...this.live])h.stop?.(t);this.loops={}}
}
