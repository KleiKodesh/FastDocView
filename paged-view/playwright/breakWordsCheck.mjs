// Every word on exactly one page, whatever stands around a page or column break: documents of random paragraphs (words, blanks,
// tabs, nikud, pictures, footnotes, line breaks, one to three breaks, indents to both sides, columns, A4 and Letter), each laid
// out at the normal pass size and at one page per pass.
//   node playwright/breakWordsCheck.mjs [--tree <repository>] [--documents <n>] [--seed <n> | --seeds <n,n,...>] [--keep <folder>] [--css-zoom <n>] [--scale <n>] [--floats] [--whole]
// A failure is made smaller first (not with --whole): the fewest paragraphs of the document that still lose a word, printed as what they hold.
// Before the random ones, the documents that once lost a word or stand for a case of their own (KNOWN).
// --floats: documents of long paragraphs with floating pictures and text boxes that text wraps around (pagedFloats.ts), among breaks, columns, kept headings and other margins.
// --css-zoom: the zoom of the window around the view; --scale: the screen's.
// --tree: the repository whose DevServer and paged view are run. The same seed always makes the same documents.
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import http from 'node:http'
import zlib from 'node:zlib'
import { createServer } from 'vite'

const argv = process.argv.slice(2)
const option = (name, otherwise) => { const at = argv.indexOf(name); return at < 0 ? otherwise : argv[at + 1] }
const here = path.dirname(fileURLToPath(import.meta.url))
const tree = path.resolve(option('--tree', path.resolve(here, '../..')))
const firstSeed = Number(option('--seed', 1)), documentsWanted = Number(option('--documents', 24))
const seeds = option('--seeds')?.split(',').map(Number) ?? Array.from({ length: documentsWanted }, (_, i) => firstSeed + i), documents = seeds.length
const cssZoom = Number(option('--css-zoom', 1)), screenScale = Number(option('--scale', 1))
const folder = path.resolve(option('--keep', path.join(here, 'break-words-files')))
fs.mkdirSync(folder, { recursive: true })
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'

// ---- The documents ----

const NIKUD = '\u05E9\u05B8\u05C1\u05DC\u05D5\u05B9\u05DD\u05B8'       // a word that ends with a point
/** A document: { isA4, columns, paragraphs: [{ indent, first, isRtl, jc, items }] }; an item is a string of text or a mark's name in braces. */
function randomDocument(seed) {
  let state = seed * 2654435761 >>> 0
  const random = () => { state ^= state << 13; state >>>= 0; state ^= state >>> 17; state ^= state << 5; state >>>= 0; return state / 4294967296 }
  const pick = list => list[Math.floor(random() * list.length)]
  const columns = random() < 0.25 ? 2 : 1
  let word = 0
  const next = () => `W${String(++word).padStart(3, '0')}`
  const paragraphs = Array.from({ length: 7 }, () => {
    const items = []
    const filler = () => pick(['{tab}', ' ', '  ', '\u00A0', NIKUD, '{picture}', '{note}', '{line}', '{tab}', ' '])
    const words = () => { for (let n = 1 + Math.floor(random() * 3); n > 0; n--) items.push(next(), ...(n > 1 ? [' '] : [])) ; if (random() < 0.06) for (let i = 0; i < 700; i++) items.push(i % 100 ? ' word' : ` ${next()}`) }
    const fillers = () => { while (random() < 0.45) items.push(filler()) }
    if (random() < 0.8) { fillers(); if (random() < 0.75) words() }
    for (let breaks = pick([0, 1, 1, 1, 1, 2, 3]); breaks > 0; breaks--) {
      fillers()
      items.push(random() < 0.75 ? '{page}' : '{column}')
      fillers()
      if (random() < 0.7) words()
    }
    fillers()
    // (an indent past the paper's edge puts words where no paper is, in Word too: KNOWN has those, with the words not to look for)
    return { items, ...pick([[0, 0], [0, 0], [0, 0], [0, 400], [720, 0], [720, -900], [-300, 0], [-720, 0], [-720, -400], [-1200, 0], [-1200, 400], [0, -900]].map(([indent, first]) => ({ indent, first }))), isRtl: random() < 0.25, jc: pick(['', '', 'center', 'end', 'both']) }
  })
  paragraphs.push({ items: [next()], indent: 0, first: 0, isRtl: false, jc: '' })
  return { isA4: random() < 0.6, columns, paragraphs }
}

/** A document of paragraphs with floating objects, about four pages: { ..., margin }. An object: `{float:<width>:<height>:<down>:<left|right>[:<its word>]}` (px at 96 dpi), at its place in the text. */
function floatDocument(seed) {
  let state = seed * 2654435761 >>> 0
  const random = () => { state ^= state << 13; state >>>= 0; state ^= state >>> 17; state ^= state << 5; state >>>= 0; return state / 4294967296 }
  const pick = list => list[Math.floor(random() * list.length)]
  let word = 0
  const next = () => `W${String(++word).padStart(3, '0')}`
  const columns = random() < 0.25 ? 2 : 1
  const paragraphs = Array.from({ length: 14 }, () => {
    const isHeading = random() < 0.2, items = [], words = isHeading ? 2 : pick([2, 15, 40, 40, 80])
    const object = () => `{float:${pick([60, 120, 200])}:${pick([40, 120, 260, 420, 600])}:${pick([0, 0, 0, 20, 90])}:${pick(['left', 'right'])}${random() < 0.5 ? `:${next()}` : ''}}`
    const places = new Set(random() < 0.45 ? [0, ...(random() < 0.4 ? [Math.floor(random() * words)] : [])] : [])
    const breakAt = random() < 0.15 ? Math.floor(random() * words) : -1
    for (let i = 0; i < words; i++) {
      if (places.has(i)) items.push(object())
      if (i === breakAt) items.push(random() < 0.75 ? '{page}' : '{column}')
      items.push(`${next()} ${pick(['', 'dolor ', 'lorem ipsum '])}`)
      if (random() < 0.01) items.push('{note}')
    }
    return { items, indent: 0, first: pick([0, 0, 400]), isRtl: random() < 0.3, jc: pick(['', '', 'both']), before: pick([0, 0, 240, 800]), after: pick([0, 160]), isKept: isHeading }
  })
  paragraphs.push({ items: [next()], indent: 0, first: 0, isRtl: false, jc: '' })
  return { isA4: random() < 0.6, columns, margin: pick([1440, 1440, 720, 2200]), paragraphs }
}

const of = (...lines) => ({ isA4: true, columns: 1, paragraphs: lines.map(line => ({ indent: 0, first: 0, isRtl: false, jc: '', ...(Array.isArray(line) ? { items: line } : line) })) })
/** A table as wide as the paper and more, hanging into both margins. */
const wideTable = (first, last) => `<w:tbl><w:tblPr><w:tblW w:w="11600" w:type="dxa"/><w:tblInd w:w="-1300" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="5800"/><w:gridCol w:w="5800"/></w:tblGrid><w:tr>${[first, last].map(word => `<w:tc><w:tcPr><w:tcW w:w="5800" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${word}</w:t></w:r></w:p></w:tc>`).join('')}</w:tr></w:tbl>`
/** A table that begins 1,700 px left of its text, as a right-to-left one wider than the paper does: `rows` rows, a word of each in the text. */
const farTable = rows => `<w:tbl><w:tblPr><w:tblW w:w="30000" w:type="dxa"/><w:tblInd w:w="-25500" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="25500"/><w:gridCol w:w="4500"/></w:tblGrid>${Array.from({ length: rows }, (_, i) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="25500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>far</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t>W${String(i + 1).padStart(3, '0')}</w:t></w:r></w:p><w:p/></w:tc></w:tr>`).join('')}</w:tbl>`
/** A text box over the margin at one side (`x`: EMU from the text's left edge). */
const textBox = (word, x) => `<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="800000" cy="400000"/><wp:wrapNone/><wp:docPr id="9" name="Box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="800000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>${word}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
/** Name: the document; `off`: its words that stand off the paper, looked for on no page. */
const KNOWN = {
  // an indent out into the gap between the columns: the paragraph's parts touch or lie over each other, and a tab stands in the one its line begins in (tabs.ts partOf)
  'columns, a tab alone between two breaks': { ...of([], { items: ['{page}', 'W011', '{page}', '{tab}', '{page}', 'W016'], indent: -720 }, ['W017']), columns: 2 },
  'columns over each other, a tab first': { ...of({ items: ['W011', '{column}', '{tab}', 'W012', '{page}', 'W016'], indent: -1200 }, ['W017']), columns: 2 },
  'columns over each other, a tab after a letter': { ...of({ items: ['W011', '{column}', 'i', '{tab}', 'W012', '{page}', 'W016'], indent: -1200 }, ['W017']), columns: 2 },
  'columns over each other, a tab at the end of the first': { ...of({ items: ['{tab}', '{line}', 'W002 ', '{page}', 'W005'], indent: -1200, jc: 'end' }), columns: 2 },
  'columns, a hanging line begins in the gap': { ...of({ items: ['{tab}', '{page}', 'W001'], first: -400, isRtl: true }), columns: 2 },
  'a note, a break, a picture': of(['W001', '{note}', '{page}', '{picture}'], ['W002']),
  'a note and breaks without text': of(['{note}', '{page}', '{column}'], ['{page}', '{page}', '{line}'], ['W001']),
  'a note, a line break, a break': of(['W001', '{column}', 'W002', '{note}', '  ', '{line}', '{page}'], ['W003']),
  'a line break and blanks, a break, a note': of(['W001', '{line}', '  ', '{page}', '{note}'], ['W002']),
  'a note on the page after an empty one': of(['{page}'], ['{page}', '{note}', 'W001'], ['W002']),
  'justified, a line break before the break': of({ items: ['W001'] }, { items: ['{line}', '{page}', 'W002'], jc: 'both' }, ['W003']),
  'justified, a line break after the break': of({ items: ['W001', '{page}', '{line}'], jc: 'both' }, ['W002']),
  'lines cut at soft hyphens, over a page\'s end': of({ items: Array.from({ length: 900 }, (_, i) => `W${String(i + 1).padStart(3, '0')}\u00ADlongerwordthanthewordbeforeandonlyoneofthemonaline `), jc: 'both' }, ['W901']),
  'a table wider than the text': of(['W001', '{page}'], { items: ['W002', 'W003'], raw: wideTable('W002', 'W003') }, ['W004', '{page}', 'W005'], { items: ['W006', 'W007'], raw: wideTable('W006', 'W007') }, ['W008']),
  'text boxes over both margins': of(['W001', '{page}'], { items: ['W002', 'W003'], inside: textBox('W002', -850000) }, ['W004', '{page}'], { items: ['W005', 'W006'], inside: textBox('W005', 5700000) }, ['W007']),
  'right to left, into both margins': of({ items: ['W001', '{page}', 'W002'], isRtl: true, indent: -1200 }, { items: ['W003', '{page}', 'W004'], isRtl: true, first: -1200 }, ['W005']),
  'a table 1,700 px into the left, over five pages': of({ items: Array.from({ length: 160 }, (_, i) => `W${String(i + 1).padStart(3, '0')}`), raw: farTable(160) }, ['W161', '{page}', 'W162']),
  'right to left, a word that cannot break, wider than the paper': of({ items: ['W001 ', '{page}', `W002${'\u05D0'.repeat(300)} W003`], isRtl: true }, ['W004', '{page}', 'W005']),
  'off the paper': { ...of(['W001', '{page}'], { items: ['W002', '{page}', 'W003'], indent: -3000 }, ['W004']), off: ['W002', 'W003'] },
  'more than a paper off': { ...of(['W001', '{page}'], { items: ['W002', '{page}', 'W003'], indent: -20000 }, ['W004']), off: ['W002', 'W003'] },
  // floating objects in two columns, at the foot of a column and of a page (pagedFloats.ts fitFloats, lift)
  'objects: headings kept with a text the drawn page does not hold': floatDocument(7005),
  'objects: the kept heading before a line sent on goes back a column': floatDocument(20162),
  'objects: two high ones under kept headings, one after the other': floatDocument(30302),
  'objects: two in one line, wider than the column': { isA4: false, columns: 2, margin: 2200, paragraphs: [{ items: ['W249 dolor '], before: 240, after: 0, isKept: true }, { items: ['{float:200:420:90:left:W251}', '{float:120:420:90:right:W253}'], before: 240, after: 160, isKept: true }, { items: [], before: 800, after: 160 }]
    .map(paragraph => ({ indent: 0, first: 0, isRtl: false, jc: '', ...paragraph })) },
}

const wordsOf = one => [...one.paragraphs.flatMap(p => p.items).join(' ').matchAll(/W\d{3}/g)].map(match => match[0])
const told = one => `${one.isA4 ? 'A4' : 'Letter'}${one.margin && one.margin !== 1440 ? `, margins ${one.margin}` : ''}${one.columns > 1 ? ', 2 columns' : ''}` + one.paragraphs.map(p => `\n       ${p.indent ? `indent ${p.indent} ` : ''}${p.first ? `first ${p.first} ` : ''}${p.isRtl ? 'rtl ' : ''}${p.before ? `before ${p.before} ` : ''}${p.after ? `after ${p.after} ` : ''}${p.isKept ? 'kept ' : ''}${p.jc} "${p.items.join('').replace(/( word)+/g, ' (words)')}"`).join('')

const DRAWING = '<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="571500" cy="571500"/><wp:docPr id="1" name="Picture"/>'
  + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
  + '<pic:nvPicPr><pic:cNvPr id="1" name="dot.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
  + '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="571500" cy="571500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
const DOT = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAAAAAA6fptVAAAACklEQVR4nGNoAAAAggCBd81ytgAAAABJRU5ErkJggg==', 'base64')
/** A floating object that the text wraps around: a picture, or a text box with a word. */
function float(width, height, down, side, word) {
  const size = `cx="${width * 9525}" cy="${height * 9525}"`, box = `<a:xfrm><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
  const picture = 'http://schemas.openxmlformats.org/drawingml/2006/picture', shape = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
  return '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="0"><wp:simplePos x="0" y="0"/>'
    + `<wp:positionH relativeFrom="column"><wp:align>${side}</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${down * 9525}</wp:posOffset></wp:positionV><wp:extent ${size}/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="9" name="Object"/>`
    + `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="${word ? shape : picture}">`
    + (word ? `<wps:wsp xmlns:wps="${shape}"><wps:cNvSpPr txBox="1"/><wps:spPr>${box}</wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>${word}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`
      : `<pic:pic xmlns:pic="${picture}"><pic:nvPicPr><pic:cNvPr id="1" name="dot.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${box}</pic:spPr></pic:pic>`)
    + '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
}
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const NAMES = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

function docxParts(one) {
  let notes = 0
  const { margin = 1440 } = one
  const run = inner => `<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="28"/></w:rPr>${inner}</w:r>`
  const item = text => text === '{page}' || text === '{column}' ? run(`<w:br w:type="${text.slice(1, -1)}"/>`) : text === '{tab}' ? run('<w:tab/>') : text === '{line}' ? run('<w:br/>')
    : text.startsWith('{float:') ? float(...text.slice(7, -1).split(':')) : text === '{picture}' ? run(DRAWING) : text === '{note}' ? run(`<w:footnoteReference w:id="${++notes}"/>`) : run(`<w:t xml:space="preserve">${text}</w:t>`)
  const joined = items => { const out = []; for (const text of items) if (!text.startsWith('{') && out.length > 0 && !out.at(-1).startsWith('{')) out[out.length - 1] += text; else out.push(text); return out }
  const paragraph = p => p.raw ?? `<w:p><w:pPr>${p.isRtl ? '<w:bidi/>' : ''}${p.isKept ? '<w:keepNext/>' : ''}<w:spacing w:before="${p.before ?? 0}" w:after="${p.after ?? 0}"/>${p.indent || p.first ? `<w:ind w:left="${p.indent}"${p.first < 0 ? ` w:hanging="${-p.first}"` : ` w:firstLine="${p.first}"`}/>` : ''}${p.jc ? `<w:jc w:val="${p.jc}"/>` : ''}</w:pPr>${p.inside ?? ''}${joined(p.inside ? p.items.slice(1) : p.items).map(item).join('')}</w:p>`
  const body = one.paragraphs.map(paragraph).join('')
  const size = one.isA4 ? 'w:w="11906" w:h="16838"' : 'w:w="12240" w:h="15840"'
  const document = `${HEAD}<w:document ${NAMES}><w:body>${body}<w:sectPr><w:pgSz ${size}/><w:pgMar w:top="${margin}" w:right="${margin}" w:bottom="${margin}" w:left="${margin}" w:header="720" w:footer="720" w:gutter="0"/>${one.columns > 1 ? '<w:cols w:num="2" w:space="720"/>' : ''}</w:sectPr></w:body></w:document>`
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml.', relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
  const note = (id, inner, kind = '') => `<w:footnote${kind} w:id="${id}"><w:p>${inner}</w:p></w:footnote>`
  return {
    '[Content_Types].xml': `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${type}document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="${type}footnotes+xml"/></Types>`,
    '_rels/.rels': `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${relation}officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${relation}image" Target="media/dot.png"/><Relationship Id="rId2" Type="${relation}footnotes" Target="footnotes.xml"/></Relationships>`,
    'word/media/dot.png': DOT,
    'word/footnotes.xml': `${HEAD}<w:footnotes ${NAMES}>${note(-1, '<w:r><w:separator/></w:r>', ' w:type="separator"')}${note(0, '<w:r><w:continuationSeparator/></w:r>', ' w:type="continuationSeparator"')}`
      + Array.from({ length: notes }, (_, i) => note(i + 1, `<w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> N${String(i + 1).padStart(3, '0')} note</w:t></w:r>`)).join('') + '</w:footnotes>',
    'word/document.xml': document,
  }
}

/** A zip of `parts`, not compressed. */
function zipOf(parts) {
  const files = [], directory = []
  let at = 0
  for (const [name, content] of Object.entries(parts)) {
    const data = Buffer.from(content), title = Buffer.from(name), crc = zlib.crc32(data)
    const common = Buffer.alloc(26)
    common.writeUInt16LE(20, 0); common.writeUInt32LE(0x5C210000, 6); common.writeUInt32LE(crc, 10); common.writeUInt32LE(data.length, 14); common.writeUInt32LE(data.length, 18); common.writeUInt16LE(title.length, 22)
    const tail = Buffer.alloc(14); tail.writeUInt32LE(at, 10)
    files.push(Buffer.from('PK\x03\x04', 'latin1'), common, title, data)
    directory.push(Buffer.from('PK\x01\x02', 'latin1'), Buffer.from([20, 0]), common, tail, title)
    at += 30 + title.length + data.length
  }
  const list = Buffer.concat(directory), end = Buffer.alloc(22), count = Object.keys(parts).length
  end.write('PK\x05\x06', 0, 'latin1'); end.writeUInt16LE(count, 8); end.writeUInt16LE(count, 10); end.writeUInt32LE(list.length, 12); end.writeUInt32LE(at, 16)
  return Buffer.concat([...files, list, end])
}

// ---- The pages ----

const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  const program = path.join(tree, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : ''))
  devServer = spawn(program, [], { cwd: path.join(tree, 'FastDocView.DevServer'), stdio: 'ignore' })
  for (let i = 0; i < 150 && !(await isUp()); i++) await new Promise(resolve => setTimeout(resolve, 200))
}
const vite = await createServer({ configFile: path.join(tree, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const address = vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`
// (the scale by the browser's own switch: under Playwright's `deviceScaleFactor` a page is told it, and laid out in the steps of 100 % all the same)
const browser = await chromium.launch({ ...(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {}), args: screenScale === 1 ? [] : [`--force-device-scale-factor=${screenScale}`, '--window-size=1000,6500'] })

/** The words drawn on each page, top to bottom, in its body and its notes: seen between the page's own edges. */
const drawnPages = () => [...document.querySelectorAll('.paged-page')].sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top).map(page => {
  const paper = page.getBoundingClientRect(), words = [], range = document.createRange()
  const walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT)
  for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const match of node.data.matchAll(/[WN]\d{3}/g)) {
    const body = node.parentElement.closest('.paged-page-body')?.getBoundingClientRect()
    range.setStart(node, match.index); range.setEnd(node, match.index + 4)
    const box = range.getBoundingClientRect(), x = (box.left + box.right) / 2, y = (box.top + box.bottom) / 2
    if (box.width > 0 && x > paper.left && x < paper.right && y > (body ?? paper).top && y < (body ?? paper).bottom) words.push(match[0])
  }
  return words.join(' ')
})

const pages = {}
let isUnanswered = false
/** As laidOut. A document whose request got no connection to the demo's own web server (seen on a Windows runner, as in layoutGolden.mjs) is laid out once more; never one that only lost a word. */
async function lost(one, perPass, name) {
  isUnanswered = false
  try { return await laidOut(one, perPass, name) } catch (error) {
    if (!isUnanswered) throw error
    console.log(`AGAIN ${name}${perPass ? ', a page a pass' : ''}: ${String(error).split('\n')[0]}`)
    return laidOut(one, perPass, name)
  }
}
/** The words of `one` missing or drawn twice, laid out at `perPass` pages a pass (0: as always); '' when none. */
async function laidOut(one, perPass, name) {
  const file = path.join(folder, `${name}.docx`)
  fs.writeFileSync(file, zipOf(docxParts(one)))
  let page = pages[perPass]
  if (!page) {
    page = pages[perPass] = await browser.newPage({ viewport: screenScale === 1 ? { width: 1000, height: 6500 } : null })
    page.on('requestfailed', request => {
      const why = request.failure()?.errorText ?? ''
      if (!/CONNECTION/.test(why)) return
      isUnanswered = true
      console.log(`REQUEST-FAILED ${request.method()} ${new URL(request.url()).pathname} ${why}`)
    })
    await page.goto(perPass ? `${address}?pagesPerPass=${perPass}` : address)
    if (cssZoom !== 1) await page.evaluate(zoom => { document.documentElement.style.zoom = String(zoom) }, cssZoom)
  }
  await page.evaluate(f => window.__pagedViewTest.open(f), file)
  await page.evaluate(() => window.__pagedViewTest.setZoom(0.25))
  let state
  for (let i = 0; i < 160; i++) { state = await page.evaluate(() => window.__pagedViewTest.state()); if (state?.isComplete || state?.isStalled || state?.estimatedTotalPages > 60) break; await page.waitForTimeout(25) }
  let drawn = null
  for (let i = 0; i < 40; i++) { const now = await page.evaluate(drawnPages); if (JSON.stringify(now) === JSON.stringify(drawn)) break; drawn = now; await page.waitForTimeout(60) }
  const seen = drawn.join(' ').split(' ').filter(Boolean), once = new Set(seen)
  const notes = Array.from({ length: one.paragraphs.flatMap(p => p.items).filter(i => i === '{note}').length }, (_, i) => `N${String(i + 1).padStart(3, '0')}`)
  const missing = [...wordsOf(one), ...notes].filter(word => !once.has(word) && !one.off?.includes(word)), twice = [...once].filter(word => seen.indexOf(word) !== seen.lastIndexOf(word))
  return [state?.isComplete !== true && `not laid out to its end (${state?.estimatedTotalPages} pages)`, missing.length > 0 && `on no page: ${missing.join(' ')}`,
    twice.length > 0 && `on more than one page: ${twice.join(' ')}`].filter(Boolean).join('; ') + (state?.isComplete !== true || missing.length > 0 || twice.length > 0 ? `\n       pages: ${drawn.map(text => text.length > 60 ? `${text.slice(0, 28)} .. ${text.slice(-28)}` : text).join('|')}` : '')
}

/** Seeds that fail for a known reason still open, with exactly what is wrong (fonts differ by system): any other problem of theirs fails the check. */
const OPEN = { win32: {}, linux: {} }[process.platform] ?? {}
let failures = 0
try {
  if (!argv.includes('--floats')) for (const [name, one] of Object.entries(KNOWN)) for (const perPass of [0, 1]) {
    const problem = await lost(one, perPass, name.replace(/\W+/g, '-'))
    if (problem) { failures++; console.log(`FAIL ${name}${perPass ? ', a page a pass' : ''}: ${problem}`) }
  }
  for (const seed of seeds) {
    for (const perPass of [0, 1]) {
      let one = argv.includes('--floats') ? floatDocument(seed) : randomDocument(seed), problem = await lost(one, perPass, `seed-${seed}`)
      if (!problem) { if (OPEN[seed]) console.log(`seed ${seed} passes now: off the list of open ones`); continue }
      if (OPEN[seed] === problem.split('\n')[0]) { console.log(`open: seed ${seed}${perPass ? ', a page a pass' : ''}: ${OPEN[seed]}`); continue }
      failures++
      console.log(`seed ${seed}${perPass ? ', a page a pass' : ''}, whole: ${problem.split('\n')[0]}`)
      if (argv.includes('--whole')) continue
      // smaller while it still fails: without a paragraph, then without an item
      const smaller = async cut => { const now = await lost(cut, perPass, `seed-${seed}-small`); if (!now) return false; one = cut; problem = now; return true }
      for (let i = one.paragraphs.length - 1; i >= 0; i--) if (one.paragraphs.length > 1) await smaller({ ...one, paragraphs: one.paragraphs.filter((_, k) => k !== i) })
      for (let i = 0; i < one.paragraphs.length; i++) for (let k = one.paragraphs[i].items.length - 1; k >= 0 && one.paragraphs[i].items.length < 90; k--)
        await smaller({ ...one, paragraphs: one.paragraphs.map((p, at) => at === i ? { ...p, items: p.items.filter((_, j) => j !== k) } : p) })
      for (let i = 0; i < one.paragraphs.length; i++) for (const plain of [{ indent: 0 }, { first: 0 }, { isRtl: false }, { jc: '' }])
        await smaller({ ...one, paragraphs: one.paragraphs.map((p, at) => at === i ? { ...p, ...plain } : p) })
      if (one.columns > 1) await smaller({ ...one, columns: 1 })
      await lost(one, perPass, `seed-${seed}-small`)
      console.log(`FAIL seed ${seed}${perPass ? ', a page a pass' : ''}: ${problem}\n       ${told(one)}`)
    }
  }
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
console.log(failures === 0 ? `ALL PASSED (${Object.keys(KNOWN).length} known documents and ${documents} random ones from seed ${seeds[0] ?? firstSeed}, each laid out twice)` : `${failures} layouts of ${documents + Object.keys(KNOWN).length} documents FAILED`)
if (!argv.includes('--keep') && failures === 0) fs.rmSync(folder, { recursive: true, force: true })
process.exit(failures === 0 ? 0 : 1)
