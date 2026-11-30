import * as T from 'https://cdn.jsdelivr.net/npm/three@0.160.0/build/three.module.js';

function palette(core,address,width,height){
  const input=new Uint32Array(core.memory.buffer,address,width*height);
  const data=new Uint8Array(4*width*height);
  for(let i=0;i<input.length;i++){
    data[4*i]=input[i]>>16; data[4*i+1]=input[i]>>8;data[4*i+2]=input[i];data[4*i+3]=255;
  }
  const map=new T.DataTexture(data,width,height);
  map.magFilter=T.LinearFilter;map.minFilter=T.LinearFilter;map.needsUpdate=true;
  return map;
}
export function makeShore(core){
  const world=new T.Scene(), camera=new T.PerspectiveCamera(52,16/9,.4,900);
  const height=new Float32Array(core.memory.buffer,core.heights(),1024*1024);
  const colorMap=palette(core,core.albedo(),1024,1024);
  const skyMap=palette(core,core.skymap(),1024,360);
  const mesh=new T.PlaneGeometry(740,880,380,440);
  mesh.rotateX(-Math.PI/2);
  const pos=mesh.attributes.position, uv=mesh.attributes.uv;
  for(let i=0;i<pos.count;i++){
    const x=pos.getX(i)+512,z=480-pos.getZ(i);
    pos.setXYZ(i,x,height[(Math.floor(z)&1023)*1024+(Math.floor(x)&1023)],-z);
    uv.setXY(i,(x+.5)/1024,(z+.5)/1024);
  }
  const uniforms={skyMap:{value:skyMap},colorMap:{value:colorMap},time:{value:0},pan:{value:0}};
  const geometryVertex='varying vec2 vUv;varying vec3 worldPos;void main(){vUv=uv;worldPos=position;gl_Position=projectionMatrix*modelViewMatrix*vec4(position,1.);}';
  const terrain=new T.Mesh(mesh,new T.ShaderMaterial({uniforms,side:T.DoubleSide,vertexShader:geometryVertex,fragmentShader:`
    varying vec2 vUv;varying vec3 worldPos;uniform sampler2D colorMap;
    void main(){vec3 c=texture2D(colorMap,vUv).rgb;float d=length(worldPos-cameraPosition);
    gl_FragColor=vec4(mix(c,vec3(.72,.43,.41),clamp(d/770.,0.,.72)),1.);}`}));
  world.add(terrain);
  const dome=new T.Mesh(new T.PlaneGeometry(2,2),new T.ShaderMaterial({uniforms,depthWrite:false,depthTest:false,
    vertexShader:'varying vec2 v;void main(){v=uv;gl_Position=vec4(position.xy,.999,1.);}',
    fragmentShader:`varying vec2 v;uniform sampler2D skyMap;uniform float pan;
    void main(){gl_FragColor=texture2D(skyMap,vec2(fract(.19+pan+.625*v.x),clamp(1.46-v.y,0.,.999)));}`}));
  dome.frustumCulled=false;dome.renderOrder=-2;world.add(dome);
  const waterGeo=new T.PlaneGeometry(2000,2000);
  waterGeo.rotateX(-Math.PI/2);waterGeo.translate(512,0,-480);
  world.add(new T.Mesh(waterGeo,new T.ShaderMaterial({uniforms,vertexShader:geometryVertex,fragmentShader:`
    uniform float time,pan;uniform sampler2D skyMap;varying vec3 worldPos;
    void main(){vec3 view=normalize(worldPos-cameraPosition);vec2 p=worldPos.xz;
    float a=sin(p.y*.83+p.x*.15+time*3.),b=sin(p.x*.55-p.y*.38+time*2.4);
    vec3 normal=normalize(vec3(.028*b,1.,.045*a));vec3 r=reflect(view,normal);
    vec3 sky=texture2D(skyMap,vec2(fract(.51+r.x*.48+pan),clamp(1.-1.32*r.y,0.,.998))).rgb;
    float fres=pow(1.-clamp(-dot(view,normal),0.,1.),3.);
    gl_FragColor=vec4(mix(vec3(.024,.075,.105),sky,.25+.61*fres)+.03*pow(max(a*b,0.),5.),1.);}`})));
  const channel=z=>512+78*Math.sin(z*.008)+31*Math.cos(z*.017);
  return function draw(renderer,t){
    const z=80+t*36,x=channel(z),k=Math.min(1,t/7),alt=30+46*(1-k*k*(3-2*k))+13*Math.cos(t*.43);
    const heading=.6*(channel(z+16)-x)/16;
    uniforms.pan.value=heading*.125;uniforms.time.value=t;
    camera.position.set(x,alt,-z);
    camera.up.set(.065*Math.sin(t*.5),1,0);
    camera.lookAt(x+heading*50,alt-5,-z-50);
    renderer.render(world,camera);
  };
}
