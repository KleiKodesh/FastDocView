const {withPage,CSS}=require('./lib');
const lorem=n=>Array.from({length:n},(_,i)=>'word'+i).join(' ');
withPage(async p=>{
 const tests={
 breakBefore:`<p>${lorem(10)}</p><p id=t style="break-before:column">X</p>`,
 breakBeforePage:`<p>${lorem(10)}</p><p id=t style="break-before:page">X</p>`,
 breakAfter:`<p id=a style="break-after:column">${lorem(10)}</p><p id=t>X</p>`,
 breakInsideAvoid:`<div style="height:150px"></div><p id=t style="break-inside:avoid">${lorem(40)}</p>`,
 noAvoid:`<div style="height:150px"></div><p id=t>${lorem(40)}</p>`,
 orphans4:`<div style="height:160px"></div><p id=t style="orphans:4;widows:1">${lorem(60)}</p>`,
 orphans1:`<div style="height:160px"></div><p id=t style="orphans:1;widows:1">${lorem(60)}</p>`,
 widows4:`<div style="height:100px"></div><p id=t style="orphans:1;widows:4">${lorem(50)}</p>`,
 widows1:`<div style="height:100px"></div><p id=t style="orphans:1;widows:1">${lorem(50)}</p>`,
 imgAvoid:`<div style="height:150px"></div><div id=t style="height:80px;background:red;display:block"></div>`,
 imgMonolithic:`<div style="height:150px"></div><img id=t style="display:block;width:50px;height:80px" src="data:image/gif;base64,R0lGODlhAQABAAAAACw=">`,
 imgTaller:`<p>a</p><img id=t style="display:block;width:50px;height:500px" src="data:image/gif;base64,R0lGODlhAQABAAAAACw="><p id=after>after</p>`,
 boxDecoClone:`<div style="height:150px"></div><div id=t style="box-decoration-break:clone;border:5px solid;padding:5px">${lorem(30)}</div>`,
 boxDecoSlice:`<div style="height:150px"></div><div id=t style="border:5px solid;padding:5px">${lorem(30)}</div>`,
 table:`<div style="height:120px"></div><table id=t style="border-collapse:collapse"><thead><tr><th id=th>HEAD</th></tr></thead><tbody>${Array.from({length:12},(_,i)=>`<tr style="break-inside:avoid"><td>row ${i}<br>line2</td></tr>`).join('')}</tbody></table>`,
 tableRowAvoid:`<div style="height:170px"></div><table><tr id=t style="break-inside:avoid"><td>a<br>b<br>c</td></tr></table>`,
 tableRowNoAvoid:`<div style="height:170px"></div><table><tr id=t><td>a<br>b<br>c</td></tr></table>`,
 float:`<div style="height:150px"></div><div id=t style="float:left;width:100px;height:100px;background:blue"></div><p>${lorem(20)}</p>`,
 floatText:`<div style="height:150px"></div><div id=t style="float:left;width:100px;background:blue">${lorem(20)}</div><p>${lorem(20)}</p>`,
 spanAll:`<p id=a>${lorem(30)}</p><h1 id=t style="column-span:all;margin:0">SPAN</h1><p id=b>${lorem(30)}</p>`,
 nested:`<p>${lorem(20)}</p><div id=t style="columns:2;column-gap:10px;column-fill:balance">${lorem(300)}</div><p id=after>after</p>`,
 nestedSpanner:`<p>${lorem(5)}</p><div id=t style="columns:2;column-gap:10px">${lorem(80)}<div style="column-span:all" id=sp>SPAN</div>${lorem(80)}</div>`,
 };
 const out={};
 for(const [k,html] of Object.entries(tests)){
  await p.setContent(`<style>${CSS}</style><div id=mc>${html}</div>`);
  out[k]=await p.evaluate(()=>{const t=document.getElementById('t');const col=r=>Math.floor(r.left/400);
   const rs=[...t.getClientRects()].map(r=>({col:col(r),x:Math.round(r.left),y:Math.round(r.top),h:Math.round(r.height),w:Math.round(r.width)}));
   const extra={};for(const id of ['th','after','a','b','sp']){const e=document.getElementById(id);if(e)extra[id]=[...e.getClientRects()].map(r=>[col(r),Math.round(r.top),Math.round(r.height)])}
   // line rects for paragraph
   const rg=document.createRange();rg.selectNodeContents(t);const lines={};for(const r of rg.getClientRects()){const c=col(r);lines[c]=lines[c]||new Set();lines[c].add(Math.round(r.top))}
   const lc=Object.fromEntries(Object.entries(lines).map(([c,s])=>[c,s.size]));
   return {rects:rs,linesPerCol:lc,extra,cs:getComputedStyle(t).boxDecorationBreak||getComputedStyle(t).webkitBoxDecorationBreak}});
  console.log(k,JSON.stringify(out[k]));
 }
 require('fs').writeFileSync(require('path').join(__dirname,'t1_out.json'),JSON.stringify(out,null,1));
});
