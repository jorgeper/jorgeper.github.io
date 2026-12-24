// Pathfinding and line of sight on the world's distance field (10 cm cells).
export class Nav{
  constructor(w){this.w=w;const G=w.G;this.s=.1;this.x0=G.x0;this.z0=G.z0;this.nx=Math.floor(G.w/2);this.nz=Math.floor(G.h/2);const n=this.nx*this.nz;this.g=new Float32Array(n);this.from=new Int32Array(n);this.st=new Uint32Array(n);this.run=0}
  shut(locked){const o=[];for(const k in this.w.doors){const D=this.w.doors[k];if(k==='portalA'||k==='portalB')continue;if(Math.abs(D.ang)>.45)continue;if(locked&&!D.locked)continue;const a=D.pivot.rotation.y,c=Math.cos(a),s=-Math.sin(a);o.push([D.pivot.position.x,D.pivot.position.z,D.pivot.position.x+c*D.w,D.pivot.position.z+s*D.w,k])}return o}
  static seg(ax,az,bx,bz,cx,cz,dx,dz){const f=(px,pz,qx,qz,rx,rz)=>(qx-px)*(rz-pz)-(qz-pz)*(rx-px);return f(ax,az,bx,bz,cx,cz)*f(ax,az,bx,bz,dx,dz)<0&&f(cx,cz,dx,dz,ax,az)*f(cx,cz,dx,dz,bx,bz)<0}
  los(ax,az,bx,bz,r=.03,doors=true){const L=Math.hypot(bx-ax,bz-az);let t=0;while(t<L){const d=this.w.dist(ax+(bx-ax)*t/L,az+(bz-az)*t/L);if(d<r)return false;t+=Math.max(.05,d*.8)}if(doors)for(const s of this.shut(false))if(s[4]!=='gate'&&Nav.seg(ax,az,bx,bz,...s))return false;return true}
  free(x,z,r=.3,out=2.5){let b=null,bd=9;for(let i=-25;i<=25;i++)for(let j=-25;j<=25;j++){const X=x+i*.1,Z=z+j*.1,d=Math.hypot(i,j)*.1;if(d<bd&&d<out&&this.w.dist(X,Z)>=r){bd=d;b=[X,Z]}}return b||[x,z]}
  path(ax,az,bx,bz,r=.21){
    const{nx,nz,s,x0,z0,g,from,st}=this,w=this.w,run=++this.run;const lock=this.shut(true);[ax,az]=this.free(ax,az,r+.02);[bx,bz]=this.free(bx,bz,r+.02);
    const I=(x,z)=>Math.floor((z-z0)/s)*nx+Math.floor((x-x0)/s),X=i=>x0+(i%nx+.5)*s,Z=i=>z0+(Math.floor(i/nx)+.5)*s,A=I(ax,az),B=I(bx,bz),tx=X(B),tz=Z(B);
    const H=[],push=(f,i)=>{H.push([f,i]);let c=H.length-1;while(c){const p=(c-1)>>1;if(H[p][0]<=H[c][0])break;[H[p],H[c]]=[H[c],H[p]];c=p}},pop=()=>{const t=H[0],e=H.pop();if(H.length){H[0]=e;let c=0;for(;;){let l=2*c+1;if(l>=H.length)break;if(l+1<H.length&&H[l+1][0]<H[l][0])l++;if(H[l][0]>=H[c][0])break;[H[l],H[c]]=[H[c],H[l]];c=l}}return t[1]};
    g[A]=0;from[A]=-1;st[A]=run*2;push(0,A);let ok=false,n=0;
    while(H.length&&n++<60000){const i=pop();if(st[i]===run*2+1)continue;st[i]=run*2+1;if(i===B){ok=true;break}const x=X(i),z=Z(i);
      for(let dz=-1;dz<=1;dz++)for(let dx=-1;dx<=1;dx++){if(!dx&&!dz)continue;const j=i+dx+dz*nx;if(st[j]===run*2+1)continue;const qx=x+dx*s,qz=z+dz*s,d=w.dist(qx,qz);if(d<r)continue;let bl=false;for(const l of lock)if(Nav.seg(x,z,qx,qz,l[0],l[1],l[2],l[3])){bl=true;break}if(bl)continue;const c=g[i]+Math.hypot(dx,dz)*s*(1+.06/(d*d+.02));if(st[j]!==run*2||c<g[j]){g[j]=c;from[j]=i;st[j]=run*2;push(c+Math.hypot(qx-tx,qz-tz),j)}}}
    if(!ok)return null;const P=[];for(let i=B;i>=0;i=from[i])P.push([X(i),Z(i)]);P.reverse();
    const o=[P[0]];let k=0;while(k<P.length-1){let m=Math.min(P.length-1,k+40);while(m>k+1&&!this.los(P[k][0],P[k][1],P[m][0],P[m][1],r-.03,false))m--;o.push(P[m]);k=m}
    o.len=0;for(let i=1;i<o.length;i++)o.len+=Math.hypot(o[i][0]-o[i-1][0],o[i][1]-o[i-1][1]);return o;
  }
}
