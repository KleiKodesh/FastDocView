const {withPage}=require('./lib');const {doc,html}=require('./gen');
const W=624,H=864; // 6.5in x 9in @96dpi
const CSS=`body{margin:0;font:16px/1.15 'DejaVu Sans'} p{margin:0 0 8px;text-align:justify}
#mc{position:absolute;left:0;top:0;width:${W}px;height:${H}px;column-width:${W}px;column-gap:0;column-fill:auto;visibility:hidden}
#mcw{position:absolute;left:0;top:0;width:${W}px;column-height:${H}px;column-wrap:wrap;column-count:1;column-gap:0;row-gap:0;column-fill:auto;visibility:hidden}
#tall{position:absolute;left:0;top:0;width:${W}px;visibility:hidden}`;
withPage(async p=>{
 await p.setContent(`<style>${CSS}</style><body></body>`);
 console.log('supports column-height:',await p.evaluate(()=>[CSS.supports('column-height','100px'),CSS.supports('column-wrap','wrap')]));
 for(const N of [250,2500,10000]){
  const blocks=doc(N,'mix');const H_=html(blocks);
  const r=await p.evaluate(({H_,W,H})=>{
   const res={};const T=()=>performance.now();
   function run(id){
    document.body.innerHTML='';const c=document.createElement('div');c.id=id;
    let t0=T();c.innerHTML=H_;document.body.appendChild(c);const tParse=T()-t0;
    t0=T();c.offsetHeight;const tLayout=T()-t0; // force layout
    return {c,tParse,tLayout};
   }
   // --- A: multicol
   for(const id of ['mc','mcw']){
    let {c,tParse,tLayout}=run(id);
    let t0=T();const cr=c.getBoundingClientRect();const ps=c.children;const brk=[];let maxCol=0;
    for(let i=0;i<ps.length;i++){const rs=ps[i].getClientRects();
      for(let j=0;j<rs.length;j++){const r=rs[j];const col= id==='mc'?Math.round((r.left-cr.left)/W):Math.floor((r.top-cr.top+0.5)/H);if(col>maxCol)maxCol=col;if(j>0)brk.push([i,col,r.height])}}
    const tRead=T()-t0;
    // char offsets of breaks via caretPositionFromPoint at top of each column (only works if column is on screen!) -> use Range binary search instead
    t0=T();const offs=[];
    for(const [i,col] of brk){const tn=ps[i].firstChild;const rg=document.createRange();let lo=0,hi=tn.length;
      // find first char whose rect is in col
      while(lo<hi){const m=(lo+hi)>>1;rg.setStart(tn,m);rg.setEnd(tn,m+1);const r=rg.getBoundingClientRect();const cc=id==='mc'?Math.round((r.left-cr.left)/W - 0.49):Math.floor((r.top-cr.top)/H);if(cc>=col)hi=m;else lo=m+1}
      offs.push(lo)}
    const tOff=T()-t0;
    res[id]={pages:maxCol+1,tParse,tLayout,tReadBlockRects:tRead,splits:brk.length,tCharOffsets:tOff};
   }
   // --- B: tall box + JS greedy
   {let {c,tParse,tLayout}=run('tall');let t0=T();const ps=c.children;const top0=c.getBoundingClientRect().top;
    const lh=Math.round(16*1.15);let pageTop=0,pages=1,splits=0;const rg=document.createRange();
    for(let i=0;i<ps.length;i++){const r=ps[i].getBoundingClientRect();const bt=r.top-top0,bb=r.bottom-top0;
      if(bb<=pageTop+H)continue;
      // crosses: get line rects
      rg.selectNodeContents(ps[i]);const lr=rg.getClientRects();const tops=[];let last=-1;
      for(const l of lr){const y=l.top-top0;if(y>last+1){tops.push([y,l.bottom-top0]);last=y}}
      // greedy: lines that fit
      let k=0;while(k<tops.length&&tops[k][1]<=pageTop+H)k++;
      if(k<2){pageTop=bt;}else{ if(tops.length-k<2)k=tops.length-2; pageTop=tops[k][0];splits++}
      pages++; while(bb>pageTop+H){ // paragraph longer than page
        let kk=tops.findIndex(t=>t[1]>pageTop+H);if(kk<0)break;pageTop=tops[kk][0];pages++;}
    }
    res.tall={pages,tParse,tLayout,tGreedy:T()-t0,splits};}
   return res;},{H_,W,H});
  console.log('N='+N, JSON.stringify(r,(k,v)=>typeof v==='number'?Math.round(v*10)/10:v));
 }
});
