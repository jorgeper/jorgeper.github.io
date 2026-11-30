// GPU version of the hierarchical Menger traversal and two-interface glass lens.
export const vaultShader=`
uniform float clock; varying vec2 screen;
float cellExit(float coord,float ray,float cell){
 float f=mod(coord+2187.,cell);return (ray<0.?f:cell-f)/max(abs(ray),.000001);
}
struct Hit{float t;vec3 n;vec3 p;};
Hit traceRay(vec3 eye,vec3 ray,float limit){
 float t=.003;vec3 normal=vec3(0,0,-1);
 for(int i=0;i<75;i++){
  if(t>limit)break;
  vec3 p=eye+t*ray,cell=floor(p+2187.);
  vec3 tile=mod(floor(cell/81.),2.);float size=0.;
  if(tile.x+tile.y+tile.z>.5)size=81.;
  else{
   float s=27.;
   for(int j=0;j<4;j++){
    vec3 digits=mod(floor(cell/s),3.);
    vec3 middle=1.-step(vec3(.5),abs(digits-1.));
    if(middle.x+middle.y+middle.z>1.5){size=s;break;}s/=3.;
   }
  }
  if(size==0.)return Hit(t,normal,p);
  vec3 ds=vec3(cellExit(p.x,ray.x,size),cellExit(p.y,ray.y,size),cellExit(p.z,ray.z,size));
  float d=min(ds.x,min(ds.y,ds.z));
  normal=ds.x<ds.y&&ds.x<ds.z?vec3(-sign(ray.x),0,0):ds.y<ds.z?vec3(0,-sign(ray.y),0):vec3(0,0,-sign(ray.z));
  t+=d+.005;
 }
 return Hit(-1.,normal,eye);
}
const vec3 light=vec3(-.46,.685,-.56);
vec3 stone(Hit h,vec3 ray){
 float halo=clamp(1.-.65*dot(ray-light,ray-light),0.,1.);
 vec3 air=mix(vec3(.056,.105,.17),vec3(.98,.64,.35),halo*halo);if(h.t<0.)return air;
 vec3 p=h.p,n=h.n;float sun=max(0.,dot(n,light));
 if(sun>.001 && traceRay(p+n*.06,light,85.).t>=0.)sun*=.13;
 vec2 uv=abs(n.x)>.5?p.zy:abs(n.y)>.5?p.xz:p.xy;
 vec2 seam=abs(mod(uv+1.5,3.)-1.5);float trim=max(0.,1.-6.*min(seam.x,seam.y));
 vec3 c=mix(vec3(.15,.29,.32),vec3(.88,.62,.38),sun)*(.48+.60*sun+.12*sin(dot(uv,vec2(.75,.41))));
 c+=vec3(1,.55,.17)*trim*.8*(.61+.39*sin(.10*p.z-clock*3.+p.y*.08));
 return mix(c,air,h.t/(160.+h.t));
}
void main(){
 float t=clock,fly=smoothstep(3.,14.,t),orb=.63*(1.-smoothstep(0.,7.,t));
 vec3 eye=vec3(-40.5)+vec3(88.*sin(orb)+2.4*sin(t*.7)*fly,44.*sin(orb)+1.9*cos(t*.64)*fly,-115.+226.*fly);
 vec3 f=normalize(vec3(-sin(orb)*.7,-sin(orb)*.38,1));
 float roll=.24*sin(t*.43)+fly*.45;
 vec3 right=normalize(cross(vec3(sin(roll),cos(roll),0),f)),up=cross(f,right);
 vec2 uv=(screen-.5)*vec2(16./9.,1.)/.93;vec3 ray=normalize(f+uv.x*right+uv.y*up);
 Hit h=traceRay(eye,ray,240.);vec3 color=stone(h,ray);
 vec3 lens=eye+17.*f+4.7*sin(t*.6)*right+2.6*cos(t*.78)*up;
 vec3 offset=eye-lens;float radius=2.3+.22*cos(12.56637*t),along=-dot(offset,ray);
 float disc=along*along-dot(offset,offset)+radius*radius;
 if(disc>0. && (h.t<0. || along-sqrt(disc)<h.t)){
  vec3 entry=eye+ray*(along-sqrt(disc)),n=normalize(entry-lens);
  vec3 inside=refract(ray,n,.74);vec3 exitPos=entry-2.*inside*dot(entry-lens,inside);
  vec3 transmit=refract(inside,-normalize(exitPos-lens),1./.74),mirror=reflect(ray,n);
  vec3 through=stone(traceRay(exitPos+.05*transmit,transmit,160.),transmit)*vec3(.63,1.2,1.37);
  vec3 reflection=stone(traceRay(entry+.05*n,mirror,120.),mirror);
  float edge=1.-max(0.,-dot(ray,n));
  color=mix(through,reflection,.13+.86*edge*edge*edge)+vec3(.64,.95,1)*edge*edge*.83;
  color+=vec3(1,.91,.68)*pow(max(0.,dot(mirror,light)),24.);
 }
 gl_FragColor=vec4(color,1.);
}`;
export const inkShader=`
uniform sampler2D ink;varying vec2 screen;
vec4 readCell(vec2 pos){
 vec2 p=clamp(pos,vec2(0),vec2(174.999,98.999));vec2 uv=(floor(p)+.5)/vec2(176.,100.),s=1./vec2(176.,100.);
 return mix(mix(texture2D(ink,uv),texture2D(ink,uv+vec2(s.x,0)),fract(p.x)),
 mix(texture2D(ink,uv+vec2(0,s.y)),texture2D(ink,uv+s),fract(p.x)),fract(p.y));
}
void main(){
 vec2 pos=vec2(screen.x,1.-screen.y)*vec2(174.,98.);
 vec4 p=readCell(pos);float d=p.b+p.a;
 float slope=readCell(pos+vec2(.7,0)).b+readCell(pos+vec2(0,.7)).a-d;
 vec3 dye=mix(vec3(.055,.66,.85),vec3(1,.29,.045),p.a/(d+.01));
 float em=d/(.45+d),fringe=.5+.5*sin(17.*d+1.6*p.x);
 float r=length((screen-.5)*vec2(640.,360.));
 gl_FragColor=vec4(vec3(.012,.022,.037)+.14*max(0.,1.-abs(r-128.)/1.1)+dye*em*(.61+.41*fringe)+vec3(.70,.84,.78)*clamp(slope*2.9,0.,1.)*em,1);
}`;
