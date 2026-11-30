const {withPage}=require('./lib');const W=624,H=864;
withPage(async p=>{
 await p.setContent(`<style>body{margin:0;font:16px/1.15 'DejaVu Sans'}p{margin:0}
 #mc{position:absolute;left:0;top:0;width:${W}px;height:${H}px;column-width:${W}px;column-gap:0;column-fill:auto}
 #mcw{position:absolute;left:0;top:0;width:${W}px;column-height:${H}px;column-wrap:wrap;column-gap:0;row-gap:0;column-fill:auto}</style><body></body>`);
 for(const id of ['mc','mcw'])for(const N of [50000,54000,60000]){
  const r=await p.evaluate(({N,W,H,id})=>{document.body.innerHTML='';const c=document.createElement('div');c.id=id;
   c.innerHTML=Array.from({length:N},(_,i)=>`<p style="break-before:column">p${i}</p>`).join('');const t0=performance.now();document.body.appendChild(c);c.offsetHeight;const t=performance.now()-t0;
   const pos=k=>{const r=c.children[k].getBoundingClientRect();return [r.left,r.top]};return {t:Math.round(t),last:pos(N-1),prev:pos(N-2),k53k:N>53000?pos(53000):null,k53760:N>53760?pos(53760):null}},{N,W,H,id});
  console.log(id,N,JSON.stringify(r));
 }
});
