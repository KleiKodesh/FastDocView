const {withPage}=require('./lib');
const L=n=>Array.from({length:n},(_,i)=>`<div class=l>L${i}</div>`).join(''); // each 20px line block
withPage(async p=>{
 const CSS=`body{margin:0;font:16px/20px 'DejaVu Sans'}p{margin:0}.l{height:20px}
 #mc{position:absolute;left:0;top:0;width:400px;height:200px;column-width:400px;column-gap:0;column-fill:auto}
 .sec{columns:2;column-gap:20px;column-fill:balance}`;
 const cases={
  shortSection:`<p style="height:40px">intro</p><div class=sec id=s>${L(15)}</div><p id=after>after</p>`,
  longSection:`<p style="height:100px">intro</p><div class=sec id=s>${L(60)}</div><p id=after>after</p>`,
  forcedOuterBreakBetweenSections:`<p style="height:40px">intro</p><div class=sec id=s>${L(6)}</div><div class=sec id=s2 style="break-before:column">${L(6)}</div>`,
  pageBreakInsideNested:`<div class=sec id=s>${L(4)}<div class=l style="break-before:page" id=after>PB</div>${L(4)}</div>`,
  balanceAll:`<p style="height:100px">intro</p><div class=sec id=s style="column-fill:balance-all">${L(60)}</div>`,
  fillAuto:`<p style="height:100px">intro</p><div class=sec id=s style="column-fill:auto">${L(30)}</div><p id=after>after</p>`,
  spanner:`<div id=s>${L(3)}<div style="column-span:all;height:20px">SPAN</div>${L(20)}</div>`,
 };
 for(const [k,h] of Object.entries(cases)){
  await p.setContent(`<style>${CSS}</style><div id=mc>${h}</div>`);
  const r=await p.evaluate(()=>{const g={};for(const d of document.querySelectorAll('.l')){const r=d.getBoundingClientRect();const page=Math.floor(r.left/400),sub=(r.left%400)>=200?1:0;const key=page+'.'+sub;(g[key]=g[key]||[]).push(d.textContent+'@'+r.top)}
   const sum=Object.fromEntries(Object.entries(g).map(([k,v])=>[k,v.length+' ['+v[0]+'..'+v[v.length-1]+']']));
   const a=document.getElementById('after');if(a){const r=a.getBoundingClientRect();sum.after=[r.left,r.top]}return sum});
  console.log(k,JSON.stringify(r));
 }
});
