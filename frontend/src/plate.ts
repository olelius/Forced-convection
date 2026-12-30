type Point = [number,number]
const clamp = (v:number, min:number, max:number) => Math.max(min,Math.min(max,v))
const poly = (points:Point[]) => points.map(([x,y],i)=>(i?'L':'M')+x.toFixed(2)+' '+y.toFixed(2)).join('')

/** C 版的平板、支座与流向示意。只在容器大小改变时重算，图形不接受外部 HTML。 */
export function plateGeometry(w:number,h:number){
  const S=Math.min(w/860,h/290),fs=clamp(Math.round(Math.min(w/62,h/16)),11,17);
  const labelW=clamp(w/10.4,48,124),labelH=clamp(Math.max(S*53,fs*3.6),39,71);
  const dy=h*.50,dx=w*.158, rise=h*.105,L=w*.708,a=w*.096,b=h*.29;
  const depth=Math.min(14*S,23);
  const at=(u: number, v=0, z=0): Point =>[dx+L*u+a*v,dy+(.45-u)*rise-b*v+z];
  const quad=(t0:number,t1:number,v0:number,v1:number,z=0)=>poly([at(t0,v0,z),at(t1,v0,z),at(t1,v1,z),at(t0,v1,z)])+'Z';
  const face=(u1:number,v1:number,u2:number,v2:number,z0:number,z1:number)=>poly([at(u1,v1,z0),at(u2,v2,z0),at(u2,v2,z1),at(u1,v1,z1)])+'Z';
  const fill=(d:string,f:string,more='')=>`<path d="${d}" fill="${f}" ${more}/>`;
  const polyLine=(p:Point[],c:string,t=1,more='')=>`<path d="${poly(p)}" stroke="${c}" stroke-width="${t}" stroke-linecap="round" stroke-linejoin="round" fill="none" ${more}/>`;

  let s=`<defs>
    <linearGradient id="base" x2=".82" y2=".21"><stop stop-color="#73999b"/><stop offset=".38" stop-color="#456f72"/><stop offset=".48" stop-color="#8aa7a6"/><stop offset="1" stop-color="#366361"/></linearGradient>
    <linearGradient id="brushed" x1=".38" y1="0" x2=".68" y2=".95"><stop stop-color="white" stop-opacity=".31"/><stop offset=".26" stop-color="white" stop-opacity=".07"/><stop offset=".42" stop-color="white" stop-opacity=".21"/><stop offset="1" stop-color="white" stop-opacity="0"/></linearGradient>
    <linearGradient id="air" x1="0" x2="1" y1="0" y2="0"><stop stop-color="#008f89" stop-opacity="0"/><stop offset=".18" stop-color="#009085" stop-opacity=".65"/><stop offset=".62" stop-color="#008678" stop-opacity=".38"/><stop offset="1" stop-color="#0f9e95" stop-opacity="0"/></linearGradient>
    <linearGradient id="gloss" x1="0" x2=".15" y1="0" y2="1"><stop stop-color="#fff"/><stop offset=".45" stop-color="#d3dfd9"/><stop offset="1" stop-color="#7b9287"/></linearGradient>
    <filter id="drop" x="-30%" y="-60%" width="175%" height="260%"><feGaussianBlur stdDeviation="${6*S}"/></filter>
    <filter id="tick-shadow" x="-40%" y="-40%" width="200%" height="230%"><feDropShadow dx="0" dy="2.3" stdDeviation="2.7" flood-color="#133d37" flood-opacity=".16"/></filter>
    <marker id="air-tip" markerWidth="8" markerHeight="7" refX="7.7" refY="3.5" orient="auto"><path d="M0 0 8 3.5 0 7 2.5 3.5Z" fill="#389f98"/></marker>
  </defs>`;
  // 流线只用来区分入口与试件；不对速度场进行物理推算。
  for(let k=0;k<12;k++){
    const y=h*(.36+k*.025);
    const off=h*(.1+(k-6)*.014);
    s+=`<path d="M0 ${y}C${w*.11} ${y+off*.4} ${w*.2} ${y-off} ${w*.43} ${y-off*.63}S${w*.81} ${y-off*.75} ${w} ${y-off*.44}" fill="none" stroke="url(#air)" stroke-width="${k%4===0?1.5:.85}" opacity="${k%4===0?.57:.31}"/>`;
  }
  s+=fill(quad(-.005,1.01,-.53,.55,depth*2.45),'#164e45',`filter="url(#drop)" opacity=".22"`);
  for(const u of [.045,.866]){
    s+=fill(face(u,-.46,u+.087,-.46,depth*1.5,depth*2.32),'#436766');
    s+=fill(face(u+.087,-.46,u+.087,-.18,depth*1.5,depth*2.32),'#2c5658');
  }
  s+=fill(face(-.01,-.55,1.01,-.55,depth*1.05,depth*1.76),'url(#base)');
  s+=fill(face(1.01,-.55,1.01,.55,depth*1.05,depth*1.76),'#3e6664');
  s+=fill(quad(-.01,1.01,-.55,.55,depth),'#b4cfc6','stroke="#80aaa5" stroke-width=".8"');
  s+=fill(face(0,-.51,1,-.51,depth*.87,depth*1.31),'#203f3f');
  s+=fill(face(1,-.51,1,.51,depth*.87,depth*1.31),'#315152');
  s+=fill(face(0,-.51,1,-.51,0,depth),'url(#plateRim)');
  s+=fill(face(1,-.51,1,.51,0,depth),'#6a777c');
  s+=fill(quad(0,1,-.51,.51),'url(#thermalFace)','stroke="#7f9ca4" stroke-opacity=".55" stroke-width="1"');
  s+=fill(quad(0,1,-.51,.51),'url(#brushed)');
  s+=fill(quad(.012,.988,-.441,.441),'none','stroke="#fdfbf0" stroke-opacity=".6" stroke-width="1.05"');
  for(let i=0;i<28;i++){
    const v=i/28-.48;
    s+=polyLine([at(.01,v),at(.99,v)],i%2===0?'#684419':'white',.65,`opacity="${i%2===0?.045:.14}"`);
  }
  // 机加工边缘、刻度与紧固件
  s+=polyLine([at(0,.51),at(0,-.51),at(1,-.51)],'#fffbe9',1.6,'opacity=".86"');
  for(let i=0;i<=84;i++){
    const u=.029+.942*i/84;
    s+=polyLine([at(u,-.5),at(u,i%5===0?-.38:-.444)],'#603310',i%5===0?1.3:.74,'opacity=".42"');
  }
  for(const u of [.032,.96]){
    for(const v of [-.33,.33]){
      const [x,y]=at(u,v);
      s+=`<ellipse cx="${x}" cy="${y}" rx="${5.3*S}" ry="${3.2*S}" fill="#294440" opacity=".49"/>
        <ellipse cx="${x}" cy="${y-.6}" rx="${4.6*S}" ry="${2.6*S}" fill="url(#gloss)"/>`;
      s+=polyLine([[x-S*1.9,y+S*.2],[x+S*1.9,y-1.2*S]],'#2e5d59',.85);
    }
  }
  for(const u of [.09,.31,.53,.75,.91]){
    const [x,y]=at(u,-.51,depth*.52);
    s+=`<circle cx="${x}" cy="${y}" r="${1.7*S}" fill="#64452e" opacity=".55"/>`;
  }
  for(const j of [-1,0,1]){
    const start=dy+(.08+j*.069)*h;
    s+=polyLine([[w*.026,start],[w*(.115+j*-.021),start-.008*h]],'#389f98',1.7,'marker-end="url(#air-tip)" opacity=".9"');
  }
  s+=`<text x="${w*.069}" y="${dy-h*.046}" font-size="${fs}" fill="#007a79" font-weight="600" text-anchor="middle">来流</text>`;
  for(const k of [-.27,.26]){
    const p1=at(.12,k),p2=at(.95,k);
    s+=polyLine([p1,p2],'#fff',1.8,'opacity=".8"');
    for(const u of [.31,.62,.905]){
      s+=fill(poly([at(u,k),at(u-.025,k+.042),at(u-.02,k),at(u-.025,k-.042)])+'Z','#fff','opacity=".93"');
    }
  }
  const probes = Array.from({length:16},(_,i)=>{
    const top = i%2===1
    const [x,y] = at(.077+.854*i/15, top ? .093 : -.093)
    const lx = w*((top ? .118 : .071)+.117*Math.floor(i/2))
    const ly = top ? labelH*.5+4 : h-labelH*.5-7
    const p = ly+(top?1:-1)*(labelH*.5+2)
    const path = poly([[lx,p],[lx,(p+y)*.5],[x,y*.76+.24*p],[x,y]])
    return {x,y,lx,ly,p,path}
  })
  return { body:s, probes, labelW, labelH, fs, radius:clamp(5.2*S,4,8) }
}
