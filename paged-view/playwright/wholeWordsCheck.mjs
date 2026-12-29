// A paragraph marked data-whole-words (WordWholeWords.cs) has no word wider than its line: random paragraphs beside an object (words of 1 to 80 letters over several
// runs, sizes, fonts, bold, capitals, letter spacing and scale, points, borders, indents, a label, a field's result, a note's mark, one to three columns), drawn without the
// object once with overflow-wrap normal and once with anywhere. A letter that stands elsewhere: a word was cut, so the mark was wrong. "small" also in 160 pt.
// Printed too: how many unmarked paragraphs have such a word (the check would see one), and how many could have been marked.
//   node playwright/wholeWordsCheck.mjs [--seed <n>] [--documents <n>]          (PAGED_CHROMIUM: another browser; a DevServer already up is used)
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import zlib from 'node:zlib'
import { fileURLToPath } from 'node:url'

const argv = process.argv.slice(2), option = (name, otherwise) => { const at = argv.indexOf(name); return at < 0 ? otherwise : Number(argv[at + 1]) }
const firstSeed = option('--seed', 1), documents = option('--documents', 12), PARAGRAPHS = 60
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const folder = path.join(path.dirname(fileURLToPath(import.meta.url)), 'whole-words-files', String(process.pid))
fs.mkdirSync(folder, { recursive: true })

function zip(files) {
  const parts = [], entries = []; let at = 0
  for (const [name, text] of files) {
    const data = Buffer.from(text), head = Buffer.alloc(30), entry = Buffer.alloc(46), crc = zlib.crc32(data)
    head.writeUInt32LE(0x04034b50, 0); head.writeUInt16LE(20, 4); head.writeUInt32LE(crc, 14); head.writeUInt32LE(data.length, 18); head.writeUInt32LE(data.length, 22); head.writeUInt16LE(name.length, 26)
    entry.writeUInt32LE(0x02014b50, 0); entry.writeUInt16LE(20, 4); entry.writeUInt16LE(20, 6); entry.writeUInt32LE(crc, 16); entry.writeUInt32LE(data.length, 20); entry.writeUInt32LE(data.length, 24)
    entry.writeUInt16LE(name.length, 28); entry.writeUInt32LE(at, 42)
    parts.push(head, Buffer.from(name), data); entries.push(entry, Buffer.from(name)); at += 30 + name.length + data.length
  }
  const directory = Buffer.concat(entries), end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(files.length, 8); end.writeUInt16LE(files.length, 10); end.writeUInt32LE(directory.length, 12); end.writeUInt32LE(at, 16)
  return Buffer.concat([...parts, directory, end])
}

function randomDocument(seed) {
  let state = seed * 2654435761 >>> 0
  const random = () => { state ^= state << 13; state >>>= 0; state ^= state >>> 17; state ^= state << 5; state >>>= 0; return state / 4294967296 }
  const pick = list => list[Math.floor(random() * list.length)], whole = (from, to) => from + Math.floor(random() * (to - from + 1))
  const columns = pick([1, 1, 2, 3]), gap = pick([360, 720]), width = pick([4000, 6000, 9000]), size = pick([20, 22, 24, 40]), face = pick(['', 'DejaVu Sans', 'Inter Black', 'Liberation Serif'])
  const letters = [...'WWMM', 'abcdefghijklmnopqrstuvwxyz', 'iljft', 'בגדזחטכלמנסעפצקרשת', 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', '0123456789-/', 'ßﬁ&amp;', '中文字', 'اللسم']
  const word = () => {
    const alphabet = [...pick(letters).replace('&amp;', '&')], length = random() < 0.6 ? whole(1, 12) : whole(10, 80), points = random() < 0.25
    let text = ''
    for (let i = 0; i < length; i++) text += pick(alphabet) + (points && random() < 0.5 ? pick(['\u05B0', '\u05B8', '\u0301']) : '') + (random() < 0.02 ? pick(['\u00AD', '\u200B', '\u00A0', '\u2060']) : '')
    return text
  }
  const escape = text => text.replace(/&/g, '&amp;')
  const look = () => `<w:rPr>${random() < 0.5 ? `<w:rFonts w:ascii="${pick(['DejaVu Sans', 'Inter Black', 'Liberation Serif', 'No Such Font', 'Liberation Mono'])}" w:hAnsi="DejaVu Sans" w:cs="Liberation Sans"/>` : ''}`
    + `${random() < 0.3 ? '<w:b/><w:bCs/>' : ''}${random() < 0.15 ? '<w:caps/>' : random() < 0.1 ? '<w:smallCaps/>' : ''}${random() < 0.15 ? `<w:spacing w:val="${pick([-20, 20, 100, 300])}"/>` : ''}`
    + `${random() < 0.08 ? `<w:w w:val="${pick([50, 150, 300])}"/>` : ''}${random() < 0.4 ? (size => `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>`)(pick([8, 16, 28, 44, 96])) : ''}`
    + `${random() < 0.05 ? '<w:bdr w:val="single" w:sz="24" w:space="1"/>' : ''}${random() < 0.1 ? '<w:vertAlign w:val="superscript"/>' : ''}</w:rPr>`
  const runs = text => {                                             // the text over one to four runs, cut anywhere
    let out = ''
    for (let from = 0; from < text.length;) { const to = random() < 0.6 ? text.length : from + whole(1, text.length - from); out += `<w:r>${look()}<w:t xml:space="preserve">${escape(text.slice(from, to))}</w:t></w:r>`; from = to }
    return out
  }
  const text = () => Array.from({ length: whole(1, 6) }, word).join(' ')
  const object = id => `<w:r><w:pict><v:rect id="r${id}" style="position:absolute;margin-left:0;margin-top:0;width:${whole(10, 90)}pt;height:30pt" fillcolor="#ccc"><w10:wrap type="square"/></v:rect></w:pict></w:r>`
  let notes = 0
  const paragraph = (_, i) => `<w:p><w:pPr>${random() < 0.15 ? `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>` : ''}${random() < 0.1 ? '<w:pBdr><w:left w:val="single" w:sz="48" w:space="20"/><w:right w:val="single" w:sz="48" w:space="20"/></w:pBdr>' : ''}`
    + `${random() < 0.3 ? '<w:bidi/>' : ''}${random() < 0.4 ? `<w:ind w:left="${pick([0, 400, 1200, -400])}" w:right="${pick([0, 300, 900])}" ${pick(['w:firstLine="700"', 'w:hanging="400"', ''])}/>` : ''}</w:pPr>${object(i)}${runs(text())}`
    + `${random() < 0.15 ? `<w:r>${look()}<w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> QUOTE x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${runs(word())}<w:r><w:fldChar w:fldCharType="end"/></w:r>${runs(text())}` : ''}`
    + `${random() < 0.1 ? `<w:hyperlink w:anchor="a">${runs(word())}</w:hyperlink>` : ''}`
    + `${random() < 0.2 ? `<w:r>${look()}<w:footnoteReference w:id="${++notes}"/></w:r>${runs(text())}` : ''}</w:p>`
  const names = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="urn:schemas-microsoft-com:office:word"'
  const types = 'application/vnd.openxmlformats-officedocument.wordprocessingml.', relations = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
  const body = Array.from({ length: PARAGRAPHS }, paragraph).join('')
  const content = zip([
    ['[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${types}document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${types}styles+xml"/><Override PartName="/word/footnotes.xml" ContentType="${types}footnotes+xml"/><Override PartName="/word/numbering.xml" ContentType="${types}numbering+xml"/></Types>`],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${relations}officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/footnotes.xml', `<w:footnotes ${names}>${Array.from({ length: notes }, (_, i) => `<w:footnote w:id="${i + 1}"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote>`).join('')}</w:footnotes>`],
    ['word/styles.xml', `<w:styles ${names}><w:docDefaults><w:rPrDefault><w:rPr>${face ? `<w:rFonts w:ascii="${face}" w:hAnsi="${face}" w:cs="${face}"/>` : ''}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="${relations}styles" Target="styles.xml"/><Relationship Id="rId3" Type="${relations}footnotes" Target="footnotes.xml"/><Relationship Id="rId1" Type="${relations}numbering" Target="numbering.xml"/></Relationships>`],
    ['word/numbering.xml', `<w:numbering ${names}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="1000" w:hanging="500"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`],
    ['word/document.xml', `<w:document ${names}><w:body>${body}<w:sectPr><w:pgSz w:w="${width + 2000}" w:h="15840"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="500" w:footer="500" w:gutter="0"/><w:cols w:num="${columns}" w:space="${gap}"/></w:sectPr></w:body></w:document>`]])
  return { content, columnPt: (width - (columns - 1) * gap) / 20 / columns }
}

const isUp = () => fetch(`${devUrl}/api/memory`).then(answer => answer.ok, () => false)
let devServer = null
if (!(await isUp())) {
  const folder = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../../FastDocView.DevServer')
  devServer = spawn(path.join(folder, 'bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: folder, stdio: 'ignore' })
  for (let i = 0; i < 150 && !(await isUp()); i++) await new Promise(resolve => setTimeout(resolve, 200))
}
const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})
const page = await browser.newPage()
let failures = 0
const sum = { marked: 0, small: 0, unmarked: 0, needed: 0 }
for (let seed = firstSeed; seed < firstSeed + documents; seed++) {
  const { content, columnPt } = randomDocument(seed), file = path.join(folder, `whole-words-${seed}.docx`)
  fs.writeFileSync(file, content)
  const opened = await (await fetch(`${devUrl}/api/documents`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ path: file }) })).json()
  const blocks = await (await fetch(`${devUrl}/api/documents/${opened.id}/blocks?first=0&count=${PARAGRAPHS + 1}`)).json()
  await page.setContent(`<style>${opened.stylesheet}\n.paged-block { display: flow-root } [style*="float:"] { display: none !important } .cut p { overflow-wrap: anywhere !important } .whole p { overflow-wrap: normal !important }</style>`
    + `<div id="box">${blocks.map(block => `<div class="paged-block word-document">${block.html}</div>`).join('')}</div>`)
  await page.evaluate(() => document.fonts.ready)
  const found = await page.evaluate(columnPt => {
    const box = document.getElementById('box'), range = document.createRange()
    const places = () => [...box.children].map(block => {
      const out = [], walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT), top = block.getBoundingClientRect().top
      for (let node; (node = walker.nextNode());) for (let i = 0; i < node.length; i++) { range.setStart(node, i); range.setEnd(node, i + 1); const r = range.getBoundingClientRect(); out.push(`${Math.round(r.left)},${Math.round(r.top - top)}`) }
      return out.join(' ')
    })
    const cutIn = width => { box.style.width = `${width}pt`; box.className = 'cut'; const cut = places(); box.className = 'whole'; const whole = places(); return cut.map((text, i) => text !== whole[i]) }
    const inColumn = cutIn(columnPt), inSmall = columnPt > 160 ? cutIn(160) : inColumn
    return [...box.children].map((block, i) => ({ mark: block.querySelector('p')?.getAttribute('data-whole-words'), cut: inColumn[i], cutSmall: inSmall[i], text: block.textContent.slice(0, 160) }))
  }, columnPt)
  for (const [i, { mark, cut, cutSmall, text }] of found.entries()) {
    if (i >= PARAGRAPHS) continue
    if (mark == null) { sum.unmarked++; if (cut) sum.needed++; continue }
    sum.marked++; if (mark === 'small') sum.small++
    if (cut || mark === 'small' && cutSmall) { failures++; console.log(`FAIL seed ${seed}, paragraph ${i}, column ${columnPt} pt, mark "${mark}": a word is wider than its line${cut ? '' : ' of 160 pt'}: ${text}`) }
  }
}
if (sum.marked === 0 || sum.needed === 0) { failures++; console.log('FAIL the documents hold no marked paragraph, or none with a word that is too wide') }
console.log(`${failures ? 'FAIL' : 'PASS'} Chromium ${browser.version()}: ${documents * PARAGRAPHS} paragraphs, ${sum.marked} marked (${sum.small} small), wrong marks ${failures}; ${sum.unmarked} not marked, ${sum.needed} of them with a word too wide for the column`)
if (!failures) fs.rmSync(folder, { recursive: true })
await browser.close()
devServer?.kill()
process.exit(failures ? 1 : 0)
