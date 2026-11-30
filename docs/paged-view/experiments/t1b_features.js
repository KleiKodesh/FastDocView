const {withPage,CSS}=require('./lib');
const lorem=n=>Array.from({length:n},(_,i)=>'word'+i).join(' ');
const GIF="data:image/gif;base64,R0lGODlhAQABAAAAACw=";
withPage(async p=>{
 const tests={
 // paragraph of 6 lines starting at y=100 -> 5 fit; widows:4 should move 2 lines? => col0 2, col1 4
 widows4:`<div style="height:100px"></div><p id=t style="orphans:1;widows:4">${lorem(36)}</p>`,
 widows1:`<div style="height:100px"></div><p id=t style="orphans:1;widows:1">${lorem(36)}</p>`,
 widows2default:`<div style="height:100px"></div><p id=t>${lorem(36)}</p>`,
 boxDecoClone:`<div style="height:100px"></div><div id=t style="box-decoration-break:clone;border:5px solid;padding:5px">${lorem(40)}</div>`,
 boxDecoSlice:`<div style="height:100px"></div><div id=t style="border:5px solid;padding:5px">${lorem(40)}</div>`,
 tallRow:`<div style="height:100px"></div><table id=tb><tr id=t><td>${Array(12).fill('x').join('<br>')}</td></tr></table>`,
 tallRowAvoid:`<div style="height:100px"></div><table id=tb><tr id=t style="break-inside:avoid"><td>${Array(6).fill('x').join('<br>')}</td></tr></table>`,
 rowShort:`<div style="height:170px"></div><table><tr id=t><td>a<br>b<br>c</td></tr></table>`,
 pageInNested:`<div id=t style="columns:2;column-gap:10px">${lorem(10)}<p id=a style="break-before:page">X</p></div>`,
 colInNested:`<div id=t style="columns:2;column-gap:10px">${lorem(10)}<p id=a style="break-before:column">X</p>${lorem(10)}</div>`,
 };
 for(const [k,html] of Object.entries(tests)){
  await p.setContent(`<style>${CSS} td{line-height:20px;padding:0} table{border-spacing:0}</style><div id=mc>${html}</div>`);
  const r=await p.evaluate(()=>{const t=document.getElementById('t');const col=r=>Math.floor(r.left/400);
   const rg=document.createRange();rg.selectNodeContents(t);const lines={};for(const r of rg.getClientRects()){if(r.width==0)continue;const c=col(r);lines[c]=lines[c]||new Set();lines[c].add(Math.round(r.left)+':'+Math.round(r.top))}
   const ex={};for(const id of ['a']){const e=document.getElementById(id);if(e)ex[id]=[...e.getClientRects()].map(r=>[Math.round(r.left),Math.round(r.top)])}
   return {rects:[...t.getClientRects()].map(r=>[col(r),Math.round(r.top),Math.round(r.height)]),lines:Object.fromEntries(Object.entries(lines).map(([c,s])=>[c,s.size])),ex}});
  console.log(k,JSON.stringify(r));
 }
 // thead repetition: check via elementFromPoint / screenshot
 await p.setContent(`<style>${CSS} td,th{line-height:20px;padding:0} table{border-spacing:0}</style><div id=mc><div style="height:120px"></div><table><thead><tr><th>HEAD</th></tr></thead><tfoot><tr><td>FOOT</td></tr></tfoot><tbody>${Array.from({length:20},(_,i)=>`<tr><td>row${i}</td></tr>`).join('')}</tbody></table></div>`);
 const th=await p.evaluate(()=>{const o=[];for(const x of [10,410,810]){const e=document.elementFromPoint(x,5);const e2=document.elementFromPoint(x,125);const e3=document.elementFromPoint(x,190);o.push([x,e&&e.textContent.slice(0,8),e2&&e2.textContent.slice(0,8),e3&&e3.textContent.slice(0,8)])}
  const rows=[...document.querySelectorAll('td')].map(td=>{const r=td.getBoundingClientRect();return td.textContent+'@'+Math.round(r.left)+','+Math.round(r.top)});return {o,rows}});
 console.log('thead',JSON.stringify(th));
 await p.screenshot({path:require('path').join(__dirname,'thead.png'),clip:{x:0,y:0,width:1200,height:210}});
});
