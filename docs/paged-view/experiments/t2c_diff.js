const {withPage}=require('./lib');const {doc,html}=require('./gen');
const W=624,H=864;
const CSS=`body{margin:0;font:16px/1.15 'DejaVu Sans'} p{margin:0 0 8px;text-align:justify}
#mc{position:absolute;left:0;top:0;width:${W}px;height:${H}px;column-width:${W}px;column-gap:0;column-fill:auto;visibility:hidden}
#tall{position:absolute;left:${W*2}px;top:0;width:${W}px;visibility:hidden}`;
withPage(async p=>{
 await p.setContent(`<style>${CSS}</style><body></body>`);
 const H_=html(doc(250,'en'));
 const r=await p.evaluate(({H_,W,H})=>{document.body.innerHTML=`<div id=mc>${H_}</div><div id=tall>${H_}</div>`;
  const mc=document.getElementById('mc'),tall=document.getElementById('tall');const out=[];
  // for each page in mc: first block and its fragment-start offset within block (in px of the tall copy)
  const ps=mc.children,ts=tall.children;
  for(let i=0;i<ps.length;i++){const rs=ps[i].getClientRects();if(rs.length>1){
    const tr=ts[i].getBoundingClientRect();
    // lines in tall
    const rg=document.createRange();rg.selectNodeContents(ts[i]);const tops=[...new Set([...rg.getClientRects()].map(l=>+(l.top).toFixed(2)))];
    out.push({i,frag:[...rs].map(r=>[Math.round(r.left/W),+r.top.toFixed(2),+r.height.toFixed(2)]),tallTop:+tr.top.toFixed(2),tallTopInPage:+(tr.top%H).toFixed(2),lineTops:tops.slice(0,3),lineH:+(tops[1]-tops[0]).toFixed(3)})}}
  return out.slice(0,6)},{H_,W,H});
 console.log(JSON.stringify(r,null,0).replace(/\},\{/g,'},\n{'));
});
