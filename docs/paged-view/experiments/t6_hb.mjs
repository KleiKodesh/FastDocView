import * as hb from 'harfbuzzjs';import fs from 'fs';import {createRequire} from 'module';
const require=createRequire(import.meta.url);const {doc}=require('./gen.js');
const data=fs.readFileSync(process.argv[2] || '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf');
const blob=new hb.Blob(data.buffer.slice(data.byteOffset,data.byteOffset+data.byteLength));const face=new hb.Face(blob);const font=new hb.Font(face);
const buf=new hb.Buffer();
function shapeAdv(s){buf.clearContents();buf.addText(s);buf.guessSegmentProperties();hb.shape(font,buf);const pos=buf.getGlyphPositions();let a=0;for(const p of pos)a+=p.xAdvance;return a}
for(const kind of ['en','mix','nik']){
 const blocks=doc(2500,kind);const chars=blocks.reduce((s,b)=>s+b.t.length,0);
 for(let rep=0;rep<2;rep++){
 let t=performance.now();let tot=0;for(const b of blocks)tot+=shapeAdv(b.t);const tPara=performance.now()-t;
 // per-word with cache (what a line breaker would do)
 t=performance.now();const cache=new Map();let nShape=0;for(const b of blocks){for(const w of b.t.split(' ')){let a=cache.get(w);if(a===undefined){a=shapeAdv(w);cache.set(w,a);nShape++}tot+=a}}const tWordCached=performance.now()-t;
 t=performance.now();for(const b of blocks){for(const w of b.t.split(' '))tot+=shapeAdv(w)}const tWord=performance.now()-t;
 console.log(kind,'rep',rep,'chars',chars,`paraShape ${tPara.toFixed(0)}ms (${(chars/tPara/1000).toFixed(2)} Mchar/s)`,`wordUncached ${tWord.toFixed(0)}ms`,`wordCached ${tWordCached.toFixed(0)}ms (unique words shaped ${nShape})`);
 }
}
