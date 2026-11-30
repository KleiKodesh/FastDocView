const {withPage}=require('./lib');const {doc,html,para}=require('./gen');
withPage(async (p,b)=>{
 await p.setContent('<div></div>');
 console.log('footnote support',JSON.stringify(await p.evaluate(()=>({floatFootnote:CSS.supports('float','footnote'),footnoteDisplay:CSS.supports('footnote-display','block'),footnotePolicy:CSS.supports('footnote-policy','line'),contentElement:CSS.supports('content','element(x)'),runningPos:CSS.supports('position','running(x)'),columnHeight:CSS.supports('column-height','10px'),zoom:CSS.supports('zoom','1.5')}))));
 // 7a transform: rects
 const t=para('mix',40);
 await p.setContent(`<style>body{margin:0;font:16px/20px 'DejaVu Sans'}</style><div id=a style="width:300px;position:absolute;left:0;top:0">${t}</div><div id=b style="width:300px;position:absolute;left:0;top:300px;transform:scale(1.5);transform-origin:0 0">${t}</div><div id=c style="width:300px;position:absolute;left:600px;top:0;zoom:1.5">${t}</div>`);
 console.log('rects',JSON.stringify(await p.evaluate(()=>Object.fromEntries(['a','b','c'].map(id=>{const e=document.getElementById(id);const r=e.getBoundingClientRect();return [id,{w:r.width,h:r.height,offsetW:e.offsetWidth,offsetH:e.offsetHeight,lines:new Set([...document.createRange().getClientRects.call((()=>{const g=document.createRange();g.selectNodeContents(e);return g})())].map(r=>Math.round(r.top))).size}]})))));
 // 7b zoom reflow: lines per paragraph at zoom z vs unzoomed
 const H_=html(doc(300,'mix'));
 for(const z of [0.75,0.9,1.1,1.25,1.5,2]){
  const r=await p.evaluate(({H_,z})=>{document.body.innerHTML=`<style>p{margin:0;font:16px/1.15 'DejaVu Sans'}</style><div id=u style="width:624px">${H_}</div><div id=z style="width:624px;zoom:${z}">${H_}</div>`;
   const lines=e=>{const g=document.createRange();g.selectNodeContents(e);let n=0,last=-1e9;for(const r of g.getClientRects()){if(r.top>last+1){n++;last=r.top}}return n};
   const u=document.getElementById('u').children,zz=document.getElementById('z').children;let diff=0,dl=0;
   for(let i=0;i<u.length;i++){const a=lines(u[i]),b=lines(zz[i]);if(a!==b){diff++;dl+=b-a}}
   return {parasWithDifferentLineCount:diff,of:u.length,netLines:dl,heightRatio:document.getElementById('z').getBoundingClientRect().height/document.getElementById('u').getBoundingClientRect().height/z}},{H_,z});
  console.log('zoom',z,JSON.stringify(r));
 }
 // 7c crispness: render text at scale 2 via transform, transform+will-change, zoom, and font-size*2 reference
 const txt='שלום עולם בְּרֵאשִׁית Hello world quick brown fox 12345';
 const mk=(st)=>`<div style="position:absolute;left:0;top:0;width:600px;font:16px/20px 'DejaVu Sans';transform-origin:0 0;${st}">${txt}</div>`;
 const variants={transform:'transform:scale(2)',willChange:'transform:scale(2);will-change:transform',zoom:'zoom:2',fontsize:'font-size:32px;line-height:40px',transform137:'transform:scale(1.37)',fontsize137:'font-size:21.92px;line-height:27.4px'};
 const res={};
 for(const [k,st] of Object.entries(variants)){await p.setContent(`<body style="margin:0;background:#fff">${mk(st)}</body>`);await p.waitForTimeout(100);
  const buf=await p.screenshot({clip:{x:0,y:0,width:900,height:60}});res[k]=buf.toString('base64');require('fs').writeFileSync(require('path').join(__dirname,`crisp_${k}.png`),buf)}
 await p.setContent('<canvas id=c></canvas>');
 const m=await p.evaluate(async(res)=>{const o={};for(const [k,b64] of Object.entries(res)){const img=new Image();img.src='data:image/png;base64,'+b64;await img.decode();const c=document.getElementById('c');c.width=img.width;c.height=img.height;const x=c.getContext('2d');x.drawImage(img,0,0);const d=x.getImageData(0,0,c.width,c.height).data;
  let ink=0,mid=0,grad=0;for(let y=0;y<c.height;y++)for(let i=0;i<c.width;i++){const p=(y*c.width+i)*4;const v=(d[p]+d[p+1]+d[p+2])/3;if(v<250)ink++;if(v>40&&v<215)mid++;if(i>0){const q=p-4;grad+=Math.abs(v-(d[q]+d[q+1]+d[q+2])/3)}}
  o[k]={inkPx:ink,midGrayFrac:+(mid/ink).toFixed(3),gradPerInk:+(grad/ink).toFixed(1)}}return o},res);
 console.log('crispness',JSON.stringify(m));
});
