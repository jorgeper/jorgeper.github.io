// Something that crosses the picture faster than the camera can catch: not a body in a place but a smear along its path.
// Two poses are drawn once, side on, as masks (red: the body, green: the eyes). A card standing in the hallway then adds up everywhere
// the shape was while the shutter was open. Being a thing in the room, the door frame hides it as it would hide a body.
import * as THREE from 'three';
const N=512,W=3.4,H=2.6,Z0=-5.4,Z1=-12.0;
export class Borron{
  constructor(g,x){
    this.g=g;const mk=()=>new THREE.WebGLRenderTarget(N,N,{depthBuffer:true});this.rt=[mk(),mk()];
    const cam=this.cam=new THREE.OrthographicCamera(-W/2,W/2,H,0,.1,6);cam.layers.enable(1);cam.rotation.y=Math.PI/2;
    const U=this.U={a:{value:this.rt[0].texture},b:{value:this.rt[1].texture},zc:{value:0},len:{value:1},op:{value:0},sd:{value:0}};
    const m=new THREE.ShaderMaterial({uniforms:U,transparent:true,depthWrite:false,side:THREE.DoubleSide,premultipliedAlpha:true,blending:THREE.NormalBlending,
      vertexShader:'varying vec3 w;void main(){vec4 p=modelMatrix*vec4(position,1.);w=p.xyz;gl_Position=projectionMatrix*viewMatrix*p;}',
      fragmentShader:`varying vec3 w;uniform sampler2D a,b;uniform float zc,len,op,sd;
        float h(vec2 p){return fract(sin(dot(p,vec2(12.9898,78.233)))*43758.5453);}
        void main(){float j=h(gl_FragCoord.xy+sd),body=0.,eye=0.;
          for(int i=0;i<28;i++){float k=(float(i)+j)/28.;                       // k 0: where it is now, 1: where it was when the shutter opened
            vec2 u=vec2((zc+len*k-w.z)/${W.toFixed(1)}+.5,(w.y+.05*sin(k*4.+sd*6.))/${H.toFixed(1)});if(u.x<0.||u.x>1.||u.y<0.||u.y>1.)continue;
            vec4 t=mix(texture2D(a,u),texture2D(b,u),smoothstep(.3,.7,fract(k*1.5+sd)));float s=smoothstep(0.,.12,k)*pow(1.-k,1.3);body+=t.r*s;eye+=t.g*s;}
          body=(1.-exp(-body/28.*85.))*op;eye=clamp(eye/28.*22.,0.,1.)*op;
          gl_FragColor=vec4(vec3(eye*.8),body);}`});
    const q=this.card=new THREE.Mesh(new THREE.PlaneGeometry(Z0-Z1,H),m);q.rotation.y=Math.PI/2;q.position.set(x,H/2,(Z0+Z1)/2);q.layers.set(1);q.frustumCulled=false;q.renderOrder=5;q.visible=false;g.world.scene.add(q);this.x=x;
  }
  /** draw the two poses of her at a run, head turned to the camera */
  bake(z){
    const g=this.g,c=g.cre,r=g.r,cam=this.cam,old=new Map(),flat={};cam.position.set(this.x+3,0,z);cam.updateMatrixWorld();cam.updateProjectionMatrix();
    const at=g.cam.position.clone();
    for(const i of[0,1]){
      g.stage(this.x,z,Math.PI,{hunch:.75,tilt:i?.7:.4,lean:.3,reach:.6,look:1});c.hold=0;
      for(const[f,s]of[[0,i?1:-1],[1,i?-1:1]]){c.feet[f].p.z+=.38*s;c.feet[f].lift=s>0?.22:0;c.feet[f].t=2}
      c.p.look=1;c.smooth=true;c.update(.0001,at);c.smooth=false;c.root.visible=true;c.root.updateMatrixWorld(true);
      c.root.traverse(o=>{if(!o.isMesh)return;const m=o.material,n=m.name||m.uuid;if(!old.has(o))old.set(o,m);const eye=m===c.M.ojo;o.material=flat[m.uuid]||(flat[m.uuid]=new THREE.MeshBasicMaterial({color:eye?0x00ff00:0xff0000,alphaMap:null,map:null,side:THREE.DoubleSide,toneMapped:false}));
        if(m.alphaTest>0&&m.map){const f=o.material;f.map=m.map;f.alphaTest=m.alphaTest;f.color.setRGB(90,0,0)}});
      const ac=r.autoClear,sh=r.shadowMap.autoUpdate;r.shadowMap.autoUpdate=false;r.setRenderTarget(this.rt[i]);r.setClearColor(0,1);r.autoClear=true;r.render(c.root,cam);r.autoClear=ac;r.shadowMap.autoUpdate=sh;r.setRenderTarget(null);
      for(const[o,m]of old)o.material=m;
    }
    for(const k in flat)flat[k].dispose();c.feet.forEach(f=>{f.lift=0;f.t=1});g.unstage();
  }
  /** z: its place now; len: how far back the smear goes; op 0 hides it */
  at(z,len,op){this.card.visible=true;this.U.zc.value=z;this.U.len.value=len;this.U.op.value=op;this.U.sd.value=(this.U.sd.value+.37)%1}
  off(){this.card.visible=false;this.U.op.value=0}
}
