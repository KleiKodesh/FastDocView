const {chromium}=require('playwright');
async function withPage(fn){const b=await chromium.launch();const p=await b.newPage({viewport:{width:1200,height:900}});
 p.on('console',m=>console.log('[page]',m.text()));try{return await fn(p,b)}finally{await b.close()}}
const CSS=`body{margin:0;font:16px/20px 'DejaVu Sans'} #mc{position:absolute;left:0;top:0;width:400px;height:200px;column-width:400px;column-gap:0;column-fill:auto;}
#mc p{margin:0}`;
// column index helper (LTR): floor((x - left)/ (colW+gap))
module.exports={withPage,CSS};
