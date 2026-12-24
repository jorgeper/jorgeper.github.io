// The camcorder: takes the linear HDR scene and turns it into a frame off an old tape.
// scene (MSAA, half float) -> blur pyramid -> exposure (1x1, lagging) -> sensor (720x576, interlaced, noisy) -> tape (screen)
import * as THREE from 'three';
const VS=`out vec2 vUv;void main(){vUv=uv;gl_Position=vec4(position.xy,0.,1.);}`;
const HASH=`
float h12(vec2 p){vec3 q=fract(vec3(p.xyx)*.1031);q+=dot(q,q.yzx+33.33);return fract((q.x+q.y)*q.z);}
float h11(float p){p=fract(p*.1031);p*=p+33.33;p*=p+p;return fract(p);}
float n1(float x){float i=floor(x),f=fract(x);f=f*f*(3.-2.*f);return mix(h11(i),h11(i+1.),f);}`;
const mk=(frag,uniforms,defines={})=>new THREE.ShaderMaterial({glslVersion:THREE.GLSL3,vertexShader:VS,fragmentShader:`precision highp float;in vec2 vUv;out vec4 o;${HASH}${frag}`,uniforms,defines,depthTest:false,depthWrite:false});

export class Camcorder{
  constructor(renderer){
    this.r=renderer;this.scene=new THREE.Scene();this.cam=new THREE.OrthographicCamera(-1,1,1,-1,0,1);
    this.quad=new THREE.Mesh(new THREE.PlaneGeometry(2,2));this.quad.frustumCulled=false;this.scene.add(this.quad);
    this.t=0;this.field=0;this.nv=0;
    // what the outside world drives
    this.p={nv:0,tear:0,noise:1,degrade:0,on:1,zoom:1,focus:0,lag:.38,gainMax:26,fade:1,roll:0,grey:0,flash:0,freeze:0};
    const n=256,d=new Uint8Array(n*n*4);let s=1234567;const rnd=()=>(s=(s*1664525+1013904223)>>>0)/4294967296;
    for(let i=0;i<d.length;i++){const g=(rnd()+rnd()+rnd()+rnd()-2)*.62;d[i]=Math.max(0,Math.min(255,128+g*127))}
    this.noise=new THREE.DataTexture(d,n,n);this.noise.wrapS=this.noise.wrapT=THREE.RepeatWrapping;this.noise.magFilter=this.noise.minFilter=THREE.LinearFilter;this.noise.needsUpdate=true;
    this.osd=null;this.aspect=4/3;this.setQuality('alta');
  }
  setQuality(q){
    this.q=q;const H={alta:768,media:648,baja:480}[q]||768,W=Math.round(H*this.aspect),ms={alta:4,media:4,baja:2}[q];
    this.dispose();this.W=W;this.H=H;const hf=(w,h,o={})=>new THREE.WebGLRenderTarget(w,h,{type:THREE.HalfFloatType,depthBuffer:false,generateMipmaps:false,...o});
    this.rt=hf(W,H,{depthBuffer:true,samples:ms});
    this.pyr=[];let w=W,h=H;for(let i=0;i<5;i++){w=Math.max(2,w>>1);h=Math.max(2,h>>1);this.pyr.push(hf(w,h))}
    this.exp=[hf(1,1),hf(1,1)];
    const SH=576,SW=Math.round(SH*this.aspect);this.SW=SW;this.SH=SH;
    this.sen=[0,1].map(()=>new THREE.WebGLRenderTarget(SW,SH,{depthBuffer:false}));
    this.mats();
  }
  setAspect(a){if(Math.abs(a-this.aspect)>.001){this.aspect=a;this.setQuality(this.q)}}
  dispose(){for(const t of[this.rt,...(this.pyr||[]),...(this.exp||[]),...(this.sen||[])])t?.dispose()}
  mats(){
    this.mDown=mk(`uniform sampler2D t;uniform vec2 px;void main(){vec3 c=texture(t,vUv).rgb*4.;c+=texture(t,vUv+px*vec2(1.2,1.2)).rgb*2.+texture(t,vUv+px*vec2(-1.2,1.2)).rgb*2.+texture(t,vUv+px*vec2(1.2,-1.2)).rgb*2.+texture(t,vUv-px*1.2).rgb*2.;c+=texture(t,vUv+px*vec2(2.4,0.)).rgb+texture(t,vUv-px*vec2(2.4,0.)).rgb+texture(t,vUv+px*vec2(0.,2.4)).rgb+texture(t,vUv-px*vec2(0.,2.4)).rgb;o=vec4(min(c/16.,vec3(60.)),1.);}`,{t:{value:null},px:{value:new THREE.Vector2()}});
    // centre weighted metering that adapts with a lag, like a cheap auto iris
    this.mExp=mk(`uniform sampler2D t,prev;uniform float dt,gmax,snap,nv;void main(){float s=0.,w=0.;for(int y=0;y<7;y++)for(int x=0;x<9;x++){vec2 u=(vec2(x,y)+.5)/vec2(9.,7.);float k=exp(-dot(u-.5,u-.5)*5.);vec3 c=min(texture(t,u).rgb,vec3(9.));s+=k*dot(c,vec3(.4,.4,.2));w+=k;}s/=w;
      float want=clamp((nv>.5?.30:.16)/max(s,1e-4),.05,gmax);float p=texture(prev,vec2(.5)).r;if(snap>.5||!(p>0.))p=want;float rate=want<p?3.4:.85;o=vec4(exp(mix(log(want),log(p),exp(-dt*rate))));}`,{t:{value:null},prev:{value:null},dt:{value:.016},gmax:{value:20},snap:{value:1},nv:{value:0}});
    const S={t:{value:null},b0:{value:null},b1:{value:null},b2:{value:null},b3:{value:null},b4:{value:null},ex:{value:null},prev:{value:null},noise:{value:this.noise},res:{value:new THREE.Vector2(this.SW,this.SH)},
      time:{value:0},field:{value:0},nv:{value:0},grey:{value:0},lag:{value:.3},nz:{value:1},deg:{value:0},focus:{value:0},no:{value:new THREE.Vector4()},fade:{value:1},snap:{value:1},asp:{value:this.aspect},zoom:{value:1}};
    this.mSen=mk(`uniform sampler2D t,b0,b1,b2,b3,b4,ex,prev,noise;uniform vec2 res;uniform float time,field,nv,grey,lag,nz,deg,focus,fade,snap,asp,zoom;uniform vec4 no;
      vec2 lens(vec2 u,float k){vec2 c=(u-.5)*vec2(asp,1.);float r=dot(c,c);c*=1.+k*r*(1.+.35*r);c/=1.+k*.42;return c/vec2(asp,1.)+.5;}
      vec3 scene(vec2 u,float f){vec3 s=texture(t,u).rgb,h=texture(b0,u).rgb,q=texture(b1,u).rgb;return f<1.?mix(s,h,f):mix(h,q,min(f-1.,1.));}
      void main(){
        // interlaced readout: only half of the lines are new in each field
        float line=floor(vUv.y*res.y);vec3 old=texture(prev,vUv).rgb;
        if(snap<.5&&mod(line,2.)!=field){o=vec4(old,1.);return;}
        float e=texture(ex,vec2(.5)).r;vec2 d=vUv-.5;float r2=dot(d*vec2(asp,1.),d*vec2(asp,1.));
        float f=clamp(.42+r2*1.1+focus*1.6+deg*.55,0.,2.);
        vec3 c;float k=.17;c.r=scene(lens(vUv,k),f).r;c.g=scene(lens(vUv,k+.006+.010*deg),f).g;c.b=scene(lens(vUv,k+.012+.020*deg),f).b;
        vec2 lu=lens(vUv,k+.006);
        vec3 bl=texture(b2,lu).rgb*.40+texture(b3,lu).rgb*.35+texture(b4,lu).rgb*.25;
        // vertical smear of a CCD under a hot spot
        vec3 sm=texture(b4,vec2(lu.x,.5)).rgb*.5+texture(b4,vec2(lu.x,.25)).rgb*.25+texture(b4,vec2(lu.x,.75)).rgb*.25;
        c+=bl*(nv>.5?.17:.10)+sm*.012;c*=e;
        float vig=1.-smoothstep(.10,.62,r2)*.72;vig*=nv>.5?1.-.38*smoothstep(.02,.40,r2):1.;c*=vig;
        float gain=clamp(log2(1.+e)/5.,0.,1.);
        vec4 g1=texture(noise,vUv*res/256.*.93+no.xy)-.5,g2=texture(noise,vUv*res/256.*vec2(.40,.47)+no.zw)-.5,g3=texture(noise,vUv*res/256.*.115+no.yz)-.5;
        float row=(h11(line+floor(time*50.)*7.13)-.5);
        vec3 outc;
        if(nv>.5){
          float l=dot(c,vec3(.52,.33,.15));l=max(0.,l-.004);
          l=1.-exp(-l*1.75);l=pow(l,.76);                       // shoulder, then video gamma
          float nl=(.055+.150*gain)*nz*(1.-.45*l);
          l+=g1.x*nl*1.25+g2.x*nl*.85+row*.016*nz*gain;
          float pat=h12(vec2(line*3.1,floor(vUv.x*res.x)));if(pat>.99985)l+=.35;      // hot pixels
          l=max(l,0.)+.016;
          vec3 tint=mix(vec3(.50,1.,.60),vec3(.80,.97,.90),grey);vec3 hi=mix(vec3(.80,1.,.80),vec3(.93,1.,.96),grey);
          outc=l*mix(tint,hi,smoothstep(.45,1.,l));outc+=vec3(-.2,.12,-.1)*g3.y*.10*nz*(1.-grey);
        }else{
          float l=dot(c,vec3(.3,.59,.11));c=mix(vec3(l),c,.72);
          c=1.-exp(-c*1.45);c=pow(max(c,0.),vec3(.62));l=dot(c,vec3(.3,.59,.11));
          float nl=(.026+.135*gain)*nz*(1.-.5*l);
          c+=(g1.x*nl*1.0+g2.x*nl*.8+row*.02*gain*nz);c+=(g3.xyz*.55+g2.yzw*.35)*nl*vec3(1.1,.45,1.3);
          outc=max(c,0.)*vec3(.98,.97,1.03)+vec3(.013,.011,.017);
        }
        outc=mix(outc,old,snap>.5?0.:lag*(nv>.5?1.:.8));
        o=vec4(clamp(outc,0.,1.),1.);
      }`,S);
    const T={t:{value:null},osd:{value:null},noise:{value:this.noise},res:{value:new THREE.Vector2(this.SW,this.SH)},time:{value:0},tear:{value:0},deg:{value:0},on:{value:1},no:{value:new THREE.Vector4()},fade:{value:1},rollv:{value:0},flash:{value:0},hasOsd:{value:0}};
    this.mTape=mk(`uniform sampler2D t,osd,noise;uniform vec2 res;uniform float time,tear,deg,on,fade,rollv,flash,hasOsd;uniform vec4 no;
      const mat3 Y=mat3(.299,.596,.211,.587,-.274,-.523,.114,-.322,.312);const mat3 R=mat3(1.,1.,1.,.956,-.272,-1.106,.621,-.647,1.703);
      vec3 smp(vec2 u){vec3 c=texture(t,u).rgb;if(hasOsd>.5){vec4 k=texture(osd,u);c=mix(c,vec3(0.),k.a*.55*(1.-k.r));c=mix(c,vec3(.93),k.r);}return c;}
      void main(){
        if(on<.5){o=vec4(0.,0.,0.,1.);return;}
        vec2 u=vUv;float fr=floor(time*25.),line=floor(u.y*res.y);float k=tear+deg*.16;
        // time base error: every line starts a hair early or late
        float jit=(h12(vec2(line,fr))-.5)*(.0009+.0040*k*k+.0016*deg)+(n1(u.y*9.+time*3.)-.5)*(.0009+.010*tear*tear);
        // torn bands
        float by=fract(time*.13+h11(floor(time*1.7))*.6),bw=.02+.16*tear*h11(fr*.37);float band=smoothstep(bw,0.,abs(u.y-by));
        float gate=step(1.-tear*.92,h11(floor(time*7.)+3.));jit+=band*gate*(.03+.22*tear)*(n1(u.y*60.+time*40.)-.35);
        float blk=floor(u.y*(6.+18.*h11(fr))) ;float bs=step(1.-tear*tear*.55,h12(vec2(blk,floor(time*14.))));jit+=bs*(h12(vec2(blk,fr+9.))-.5)*.20*tear;
        // head switching at the bottom of the frame
        float hs=smoothstep(.026,.0,u.y);jit+=hs*(.030+.05*h11(fr))*(.4+k);
        u.x+=jit;u.y=fract(u.y+rollv);
        float px=1./res.x;
        vec3 c0=Y*smp(u);float l=c0.x,lm=(Y*smp(u-vec2(px*1.6,0.))).x,lp=(Y*smp(u+vec2(px*1.6,0.))).x;
        l+=(l-.5*(lm+lp))*(.42-.2*deg);l=mix(l,(l+lm+lp)/3.,.25+.45*deg);
        vec2 q=vec2(0.);float cs=px*(3.2+3.*deg);for(int i=0;i<4;i++)q+=(Y*texture(t,u+vec2(cs*(float(i)-2.4),0.)).rgb).yz;q*=.25;
        // tracking noise, dropouts
        float nb=texture(noise,vec2(u.x*1.6+no.x,line/210.+no.y)).x,nf=texture(noise,vec2(u.x*3.1+no.z,line/256.+no.w)).y;
        float dr=step(.9992-.012*k*k-.0012*deg,h12(vec2(line,fr*1.7)));float dx=h12(vec2(line+5.,fr));dr*=smoothstep(0.,.01,u.x-dx)*smoothstep(.05+.25*k,.0,u.x-dx);
        l=mix(l,.85+.3*nf,dr*step(.35,nf+.3));
        float tb=(band*gate*tear+hs*(.5+k)+bs*tear*.55);l=mix(l,smoothstep(.42,.72,nb)*1.05,clamp(tb*.80,0.,.92));q*=1.-clamp(tb,0.,1.);
        l+=(nf-.5)*(.035*deg+.22*tear*tear);
        q+=vec2(.05,-.04)*tear*band;
        vec3 c=R*vec3(l,q);
        c*=.955+.045*cos(6.28318*vUv.y*res.y);                 // faint line structure
        c=mix(c,vec3(.85,1.,.9),flash);c*=fade;
        vec2 e=min(vUv,1.-vUv);c*=smoothstep(0.,.006,e.x)*smoothstep(0.,.006,e.y);
        c+=(h12(gl_FragCoord.xy+time)-.5)/255.;o=vec4(c,1.);
      }`,T);
    this.snap=3;
  }
  pass(m,target){this.quad.material=m;this.r.setRenderTarget(target);this.r.render(this.scene,this.cam)}
  /** render `scene` through `camera`; opts.view selects an independent history (live second camera) */
  /** what can be seen through, or has holes, goes on layer 1 and stays out of the depth pass */
  sortLayers(scene){scene.traverse(o=>{if(!(o.isMesh||o.isPoints||o.isSprite))return;const m=[].concat(o.material);if(o.isPoints||m.some(q=>q.transparent||q.alphaTest>0||q.alphaMap||q.isShaderMaterial||!q.depthWrite))o.layers.set(1)});this.pre=new THREE.MeshBasicMaterial({colorWrite:false,polygonOffset:true,polygonOffsetFactor:1,polygonOffsetUnits:2})}
  /** depth first, so that the costly surfaces are only shaded where they are really seen */
  draw(scene,camera){
    const r=this.r;if(this.pre&&!this.noPre){const s=r.shadowMap,a=s.autoUpdate,n=s.needsUpdate;s.autoUpdate=false;s.needsUpdate=false;camera.layers.set(0);scene.overrideMaterial=this.pre;const ac=r.autoClear;r.autoClear=false;r.render(scene,camera);scene.overrideMaterial=null;camera.layers.enable(1);s.autoUpdate=a;s.needsUpdate=n;r.render(scene,camera);r.autoClear=ac}else r.render(scene,camera);
  }
  render(scene,camera,dt,toScreen=true){
    const r=this.r,p=this.p;this.t+=dt;r.setRenderTarget(this.rt);r.setClearColor(0,1);r.clear();this.draw(scene,camera);
    let src=this.rt.texture,w=this.W,h=this.H;
    for(const d of this.pyr){this.mDown.uniforms.t.value=src;this.mDown.uniforms.px.value.set(1/w,1/h);this.pass(this.mDown,d);src=d.texture;w=d.width;h=d.height}
    const nvb=p.nv>.5?1:0;if(nvb!==this.nv){this.nv=nvb}
    const E=this.mExp.uniforms;E.t.value=this.pyr[4].texture;E.prev.value=this.exp[0].texture;E.dt.value=dt;E.gmax.value=p.gainMax;E.snap.value=this.snap>0?1:0;E.nv.value=nvb;this.pass(this.mExp,this.exp[1]);this.exp.reverse();
    const U=this.mSen.uniforms;U.t.value=this.rt.texture;this.pyr.forEach((q,i)=>U['b'+i].value=q.texture);U.ex.value=this.exp[0].texture;U.prev.value=this.sen[0].texture;
    const rn=Math.random;U.no.value.set(rn(),rn(),rn(),rn());U.time.value=this.t%1000;this.field^=1;U.field.value=this.field;U.nv.value=nvb;U.grey.value=p.grey;U.lag.value=p.lag;U.nz.value=p.noise;U.deg.value=p.degrade;U.focus.value=p.focus;U.snap.value=this.snap>0?1:0;U.zoom.value=p.zoom;
    this.pass(this.mSen,this.sen[1]);this.sen.reverse();if(this.snap>0)this.snap--;
    if(toScreen)this.present();
  }
  present(target=null){
    const T=this.mTape.uniforms,p=this.p,rn=Math.random;T.t.value=this.sen[0].texture;T.osd.value=this.osd;T.hasOsd.value=this.osd?1:0;T.time.value=this.t%1000;T.tear.value=p.tear;T.deg.value=p.degrade;T.on.value=p.on;T.no.value.set(rn(),rn(),rn(),rn());T.fade.value=p.fade;T.rollv.value=p.roll;T.flash.value=p.flash;this.pass(this.mTape,target);
  }
  cut(){this.snap=3}
}
