// repeated timings, per-script, + check multicol vs tall-greedy break agreement, + column-count cliff
const {withPage}=require('./lib');const {doc,html}=require('./gen');
const W=624,H=864;
const CSS=`body{margin:0;font:16px/1.15 'DejaVu Sans'} p{margin:0 0 8px;text-align:justify;orphans:2;widows:2}
#mc{position:absolute;left:0;top:0;width:${W}px;height:${H}px;column-width:${W}px;column-gap:0;column-fill:auto;visibility:hidden}
#tall{position:absolute;left:0;top:0;width:${W}px;visibility:hidden}`;
const med=a=>a.slice().sort((x,y)=>x-y)[a.length>>1];
withPage(async p=>{
 await p.setContent(`<style>${CSS}</style><body></body>`);
 for(const kind of ['en','he','mix','nik']){
  for(const N of [250,2500]){
   const H_=html(doc(N,kind));
   const r=await p.evaluate(({H_,W,H})=>{const T=()=>performance.now();const out={mc:[],tall:[],mcRead:[],tallRead:[]};let agree=null;
    for(let rep=0;rep<5;rep++)for(const id of (rep%2?['tall','mc']:['mc','tall'])){
     document.body.innerHTML='';const c=document.createElement('div');c.id=id;c.innerHTML=H_;
     let t0=T();document.body.appendChild(c);c.offsetHeight;out[id].push(T()-t0);
     t0=T();const ps=c.children;const cr=c.getBoundingClientRect();
     if(id==='mc'){const firstOnPage=[];for(let i=0;i<ps.length;i++){const rs=ps[i].getClientRects();for(let j=0;j<rs.length;j++){const col=Math.round((rs[j].left-cr.left)/W);if(firstOnPage[col]===undefined)firstOnPage[col]=[i,Math.round(rs[j].height)]}}out.mcRead.push(T()-t0);window._mc=firstOnPage}
     else{ // greedy: lines; returns for each page first (block, consumed-lines-height?) 
      const top0=cr.top;let pageTop=0;const firstOnPage=[[0,null]];const rg=document.createRange();
      for(let i=0;i<ps.length;i++){const r=ps[i].getBoundingClientRect();let bt=r.top-top0;const bb=r.bottom-top0;
       while(bb>pageTop+H){ rg.selectNodeContents(ps[i]);const tops=[];let last=-1e9;for(const l of rg.getClientRects()){const y=l.top-top0;if(y>last+1){tops.push([y,l.bottom-top0]);last=y}}
         let k=tops.findIndex(t=>t[1]>pageTop+H); if(k<0)break; // only margin overflows
         const before=tops.filter(t=>t[0]>=pageTop).length? k - tops.findIndex(t=>t[0]>=pageTop):0;
         let start=tops.findIndex(t=>t[0]>=pageTop);
         let n=k-start; // lines on this page
         if(n<2&&start===0){pageTop=bt;} else { if(tops.length-k<2&&start===0) k=Math.max(tops.length-2,0); pageTop=tops[k][0]; }
         firstOnPage.push([i,null]);
       }}
      out.tallRead.push(T()-t0);window._tall=firstOnPage;}
    }
    const a=window._mc.map(x=>x[0]),b=window._tall.map(x=>x[0]);let diff=0;for(let i=0;i<Math.max(a.length,b.length);i++)if(a[i]!==b[i])diff++;
    return {out,pagesMc:a.length,pagesTall:b.length,pageStartBlockDiffs:diff,chars:H_.length};},{H_,W,H});
   console.log(kind,'N='+N,'chars',r.chars,'pages',r.pagesMc,r.pagesTall,'diffs',r.pageStartBlockDiffs,
    'layout ms med mc',med(r.out.mc).toFixed(1),'tall',med(r.out.tall).toFixed(1),'| read mc',med(r.out.mcRead).toFixed(1),'tallGreedy',med(r.out.tallRead).toFixed(1),
    '| ms/page mc',(med(r.out.mc)/r.pagesMc).toFixed(2),'tall',(med(r.out.tall)/r.pagesMc).toFixed(2));
  }
 }
 // column cliff: one tiny paragraph per column via forced breaks
 for(const N of [100,1000,5000,20000]){
  const r=await p.evaluate(({N,W})=>{document.body.innerHTML='';const c=document.createElement('div');c.id='mc';
   c.innerHTML=Array.from({length:N},(_,i)=>`<p style="break-before:column">p${i}</p>`).join('');const t0=performance.now();document.body.appendChild(c);c.offsetHeight;const t=performance.now()-t0;
   const last=c.lastElementChild.getBoundingClientRect();return {t,lastCol:Math.round(last.left/W),scrollW:c.scrollWidth}},{N,W});
  console.log('forced-break columns N='+N,JSON.stringify(r),'us/column',(r.t*1000/N).toFixed(1));
 }
});
