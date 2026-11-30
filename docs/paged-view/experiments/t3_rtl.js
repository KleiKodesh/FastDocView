const {withPage}=require('./lib');const {para}=require('./gen');
const W=300,H=100;
withPage(async p=>{
 const paras=[['he',para('he',60)],['en',para('en',60)],['mix',para('mix',60)],['nik',para('nik',40)]];
 for(const dir of ['rtl','ltr']){
  await p.setContent(`<style>body{margin:0;font:16px/20px 'DejaVu Sans'}p{margin:0}
  #mc{position:absolute;left:50px;top:0;width:${W}px;height:${H}px;column-width:${W}px;column-gap:20px;column-fill:auto;direction:${dir}}</style>
  <div id=mc>${paras.map(([k,t])=>`<p id=${k} dir=${k==='en'?'ltr':'rtl'}>${t}</p>`).join('')}</div>`);
  const r=await p.evaluate(({W})=>{const c=document.getElementById('mc');const cr=c.getBoundingClientRect();const o={container:[cr.left,cr.right],scrollW:c.scrollWidth};
   for(const id of ['he','en','mix','nik']){const e=document.getElementById(id);o[id]=[...e.getClientRects()].map(r=>{
     // column index: ltr: (left-cr.left)/(W+gap); rtl: (cr.right-right)/(W+gap)
     const idx=getComputedStyle(c).direction==='rtl'?Math.round((cr.right-r.right)/(W+20)):Math.round((r.left-cr.left)/(W+20));return {idx,left:Math.round(r.left),top:r.top,h:r.height}})}
   // break char offsets per paragraph, using Range char rects
   const rg=document.createRange();for(const id of ['he','mix','nik']){const tn=document.getElementById(id).firstChild;let prev=null;const br=[];
     for(let i=0;i<tn.length;i++){rg.setStart(tn,i);rg.setEnd(tn,i+1);const r=rg.getBoundingClientRect();if(r.width===0)continue;const col=Math.floor((r.left-cr.left)/(W+20)+1e3);if(prev!==null&&col!==prev)br.push(i);prev=col}o[id+'_charBreaks']=br}
   return o},{W});
  console.log(dir,JSON.stringify(r));
  await p.screenshot({path:require('path').join(__dirname,`rtl_${dir}.png`),clip:{x:0,y:0,width:1200,height:110}});
 }
 // same break offsets regardless of container direction?
 // thead with break-inside:avoid
 await p.setContent(`<style>body{margin:0;font:16px/20px 'DejaVu Sans'}td,th{padding:0;line-height:20px}table{border-spacing:0}
 #mc{position:absolute;left:0;top:0;width:400px;height:200px;column-width:400px;column-gap:0;column-fill:auto}</style><div id=mc><div style="height:120px"></div><table><thead style="break-inside:avoid"><tr><th>HEAD</th></tr></thead><tfoot style="break-inside:avoid"><tr><td>FOOT</td></tr></tfoot><tbody>${Array.from({length:20},(_,i)=>`<tr><td>row${i}</td></tr>`).join('')}</tbody></table></div>`);
 const th=await p.evaluate(()=>{const o=[];for(const x of [10,410,810]){o.push([x,document.elementFromPoint(x,5)?.textContent,document.elementFromPoint(x,190)?.textContent])}
  return {o,thRects:[...document.querySelector('th').getClientRects()].map(r=>[r.left,r.top]),firstRowsPerCol:[...document.querySelectorAll('tbody td')].map(td=>{const r=td.getBoundingClientRect();return td.textContent+'@'+r.left+','+r.top}).filter(s=>/,0$|,20$/.test(s))}});
 console.log('thead avoid',JSON.stringify(th));
 await p.screenshot({path:require('path').join(__dirname,'thead_avoid.png'),clip:{x:0,y:0,width:1200,height:210}});
});
