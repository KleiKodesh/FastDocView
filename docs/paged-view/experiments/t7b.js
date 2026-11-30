const {withPage}=require('./lib');const {doc,html}=require('./gen');
withPage(async p=>{
 const txt='שלום עולם בְּרֵאשִׁית Hello world quick brown fox 12345';
 const metric=async()=>{const b64=(await p.screenshot({clip:{x:0,y:0,width:900,height:60}})).toString('base64');
  return p.evaluate(async b64=>{const img=new Image();img.src='data:image/png;base64,'+b64;await img.decode();const c=document.createElement('canvas');c.width=img.width;c.height=img.height;const x=c.getContext('2d');x.drawImage(img,0,0);const d=x.getImageData(0,0,c.width,c.height).data;let ink=0,mid=0;for(let i=0;i<d.length;i+=4){const v=(d[i]+d[i+1]+d[i+2])/3;if(v<250)ink++;if(v>40&&v<215)mid++}return {ink,midGrayFrac:+(mid/ink).toFixed(3)}},b64)};
 for(const wc of ['auto','transform']){
  await p.setContent(`<body style="margin:0;background:#fff"><div id=d style="position:absolute;left:0;top:0;width:600px;font:16px/20px 'DejaVu Sans';transform-origin:0 0;will-change:${wc};transform:scale(1)">${txt}</div></body>`);
  await p.waitForTimeout(200);await p.evaluate(()=>{document.getElementById('d').style.transform='scale(2)'});await p.waitForTimeout(500);
  const m=await metric();await p.screenshot({path:require('path').join(__dirname,`crisp_dyn_${wc}.png`),clip:{x:0,y:0,width:900,height:60}});console.log('scale 1->2, will-change',wc,JSON.stringify(m));
 }
 // cost: zoom change vs transform change on 2500 paragraphs
 const H_=html(doc(2500,'mix'));
 const r=await p.evaluate(H_=>{document.body.innerHTML=`<style>p{margin:0 0 8px;font:16px/1.15 'DejaVu Sans'}</style><div id=c style="width:624px;transform-origin:0 0">${H_}</div>`;const c=document.getElementById('c');c.offsetHeight;const o={};
  for(const z of [1.25,1.5,1]){let t=performance.now();c.style.zoom=z;c.offsetHeight;o['zoom'+z]=+(performance.now()-t).toFixed(1)}
  for(const z of [1.25,1.5,1]){let t=performance.now();c.style.transform=`scale(${z})`;c.offsetHeight;o['transform'+z]=+(performance.now()-t).toFixed(1)}
  return o},H_);
 console.log('restyle+layout ms (2500 paras ~345 pages)',JSON.stringify(r));
});
