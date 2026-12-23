/**
 * What DocxScriptExpression is held against, made by JavaScript itself.
 *   node cases.mjs <out folder> <file.docx> [random cases = 100000] [seed = 1]
 * same.txt: random patterns without words (\w \b), with VS Code's flags, and the matches VS Code's Searcher.next gives (textModelSearch.ts).
 * words.txt: patterns with words, usual and random, no expected result: Program.cs asks ICU. texts.txt: the docx's paragraphs, one a line.
 * Prints JavaScript's own time for the speed patterns over those paragraphs. Fields are tab separated, written as JSON strings in ASCII.
 */
import fs from 'node:fs'
import path from 'node:path'
import zlib from 'node:zlib'

const [out, docx, count = '100000', seedText = '1'] = process.argv.slice(2)
fs.mkdirSync(out, { recursive: true })
const quoted = (text) => JSON.stringify(text).replace(/[\u007f-\uffff]/g, (c) => '\\u' + c.charCodeAt(0).toString(16).padStart(4, '0'))

/** textModelSearch.ts Searcher.next, over one line: [start, length, each group's start and length] */
function matchesOf(regex, text, limit = 500) {
  const found = []
  regex.lastIndex = 0
  let start = -1, length = 0
  while (found.length < limit && start + length !== text.length) {
    const match = regex.exec(text)
    if (!match) break
    if (match.index === start && match[0].length === length) {
      if (length > 0) break
      regex.lastIndex += text.codePointAt(regex.lastIndex) > 0xffff ? 2 : 1
      continue
    }
    start = match.index
    length = match[0].length
    found.push(match.indices ? match.indices.map((at) => (at ? `${at[0]},${at[1] - at[0]}` : '-')).join('|') : start)
  }
  return found
}

let seed = Number(seedText)
const random = (n) => {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) % n
}
const pick = (list) => list[random(list.length)]
const CHARACTERS = [...'abksKZ1_- .x,;:\'"/', 'א', 'ב', 'ת', '\u05b8', '\u05c1', '\u05be', '\u05f3', '\u05f4', '\ufeff', '\u0085', '\u212a', '\u017f', '\u{1f600}', '\u00a0', '\u0663', '\u2028', '\u200f', '\u2019']
const LETTERS = ['a', 'b', 'k', 's', 'K', '1', '_', '-', ' ', 'א', 'ב', '\u05b8', '\\.', 'x', '\\x41', "'", '"']
const PLAIN = ['\\d', '\\s', '\\S', '\\D', '.', '[ab]', '[^a]', '[a-k]', '[א-ת]', '[^\\sא]', '[\\u0591-\\u05C7]', '[^]', '[\\S]', '[\\d-]']
const WORDS = ['\\w', '\\W', '[\\w-]', '[^\\w]', '[\\w"]', '\\w', '[^\\W]']
function pattern(hasWords) {
  let groups = 0
  const sets = hasWords ? [...PLAIN, ...WORDS, ...WORDS] : PLAIN
  const edges = hasWords ? ['^', '$', '\\b', '\\b', '\\b', '\\B'] : ['^', '$']
  const atom = (depth) => {
    const kind = random(14)
    if (kind < 5 || depth <= 0) return pick(LETTERS)
    if (kind < 8) return pick(sets)
    if (kind < 9 || (hasWords && kind < 10)) return pick(edges)
    if (kind < 11) { groups++; return `(${either(depth - 1)})` }
    if (kind < 12) return `(?:${either(depth - 1)})`
    if (kind < 13) return pick(['(?=', '(?!', '(?<=', '(?<!']) + either(depth - 1) + ')'
    return groups ? `\\${1 + random(groups)}` : pick(LETTERS)
  }
  const term = (depth) => {
    const item = atom(depth)
    return edges.includes(item) || /^\(\?(=|!|<=|<!)/.test(item) || random(3) ? item : item + pick(['*', '+', '?', '*?', '+?', '??', '{2}', '{1,2}', '{0,1}?'])
  }
  const sequence = (depth) => Array.from({ length: 1 + random(3) }, () => term(depth)).join('')
  const either = (depth) => (random(4) ? sequence(depth) : `${sequence(depth)}|${random(6) ? sequence(depth) : ''}`)
  return either(2)
}
const textOf = (longest) => Array.from({ length: random(longest) }, () => pick(CHARACTERS)).join('')
const isValid = (source) => { try { return !!new RegExp(source, 'gu') } catch { return false } }

const same = []
while (same.length < Number(count)) {
  const source = pattern(false), text = textOf(10), flags = random(2) ? '' : 'i'
  if (isValid(source)) same.push([source, flags, text].map(quoted).join('\t') + '\t' + matchesOf(new RegExp(source, 'dgu' + flags), text).join(';'))
}
// by hand: what differs between the engines (design notes, NOTES.md)
for (const [source, text] of [
  ['x*', 'xa'], ['x*', 'x'], ['', 'ab'], ['$', 'a'], ['^$', ''], ['(a)|(b)', 'ab'], ['a|', 'ba'], ['(?<n>a)(b)', 'ab'], ['(a)?\\1b', 'b'], ['[+-[]', 'a+Z['], ['[]', 'a'], ['[^]', 'a'], ['\\cJ|\\x41|\\u0042', 'AB'], ['a{2,}?', 'aaa'], ['.', '\u{1f600}a'],
  ['\\s+', 'a\u00a0b\ufeffc\u0085d'], ['.', 'a\u2028b'], ['\\d+', '12 \u0663'], ['[א-ת][\\u05b0-\\u05bc]*', 'שָׁלוֹם'],
]) if (source) same.push([source, '', text].map(quoted).join('\t') + '\t' + matchesOf(new RegExp(source, 'dgu'), text).join(';'))
fs.writeFileSync(path.join(out, 'same.txt'), same.join('\n'))

// the words: ICU is asked. The hand-made ones first, on two lines of everyday text
const LINE = "אמר רבי עקיבא: שבת שלום, ושבת הגדול. בשבת (דף כ״ג ע\"א) נאמר 'טוב' - עמ' 125, שנת תשפ\"ז, ר׳ מאיר; Rabbi Akiva's Shabbat 24:7, on 12/05/2026 3.14 U.S.A 1,000 (א). -- a_b"
const POINTED = 'בְּרֵאשִׁית הָיָה הָאוֹר. שַׁבָּת שָׁלוֹם, כָּל־הַיּוֹם; כל־היום רַשִׁ״י'
const USUAL = ['\\b', '\\B', '\\w', '\\W', '\\w+', '\\W+', '\\bשבת\\b', '\\bש', 'ת\\b', '\\b[א-ת]+\\b', '\\b\\d+\\b', '\\b[a-z]+\\b', '\\b[א-ת\\u0591-\\u05C7]+\\b', '\\b\\w+\\b', '\\bע\\b', '\\bעמ\\b', 'ש\\w+', '(\\w+) (\\w+)',
  '\\b(ש|ה)\\w*', '[^\\w\\s]', '[\\w"]+', '\\Bש', 'ב\\B', '\\b\\S+\\b', '\\b.', '.\\b', '\\d\\b', '\\b\\d', '[א-ת]{2}\\b', '\\bא?ב', '\\w+"\\w', 'דף \\w+', '\\bכל\\b', '\\bAkiva\\b', '\\bעא\\b', '\\bע"א\\b', '\\b[א-ת]{4}\\b']
// what is a letter of a word: spacing, enclosing and non-spacing marks, the joiners, letter numbers, circled letters
const RARE = 'क\u0903ख a\u200cb a\u200db a\u0488b \u2160\u2161 \u24b6x a\u00adb a\u203fb'
const words = []
for (const text of [LINE, POINTED, RARE]) for (const source of USUAL) words.push(['usual', source, '', text].map(quoted).join('\t'))
for (let i = 0; i < Number(count) / 4; i++) words.push(['usual, random text', pick(USUAL), '', textOf(14)].map(quoted).join('\t'))
for (let i = 0; i < Number(count) / 4;) {
  const source = pattern(true)
  if (!isValid(source) || !/\\[wWbB]/.test(source)) continue
  words.push(['random', source, '', textOf(10)].map(quoted).join('\t'))
  i++
}
fs.writeFileSync(path.join(out, 'words.txt'), words.join('\n'))

/** word/document.xml's paragraphs, each its text runs joined. */
function paragraphsOf(file) {
  const zip = fs.readFileSync(file)
  let end = zip.length - 22
  while (zip.readUInt32LE(end) !== 0x06054b50) end--
  for (let at = zip.readUInt32LE(end + 16), n = zip.readUInt16LE(end + 10); n > 0; n--) {
    const nameLength = zip.readUInt16LE(at + 28)
    if (zip.toString('utf8', at + 46, at + 46 + nameLength) === 'word/document.xml') {
      const local = zip.readUInt32LE(at + 42), start = local + 30 + zip.readUInt16LE(local + 26) + zip.readUInt16LE(local + 28)
      const data = zip.subarray(start, start + zip.readUInt32LE(at + 20))
      const xml = (zip.readUInt16LE(at + 10) === 8 ? zlib.inflateRawSync(data) : data).toString('utf8')
      return [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((p) => [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join('').replace(/[\r\n]/g, ' '))
    }
    at += 46 + nameLength + zip.readUInt16LE(at + 30) + zip.readUInt16LE(at + 32)
  }
  throw new Error('no word/document.xml')
}
const texts = paragraphsOf(docx)
fs.writeFileSync(path.join(out, 'texts.txt'), texts.join('\n'))
console.log(`texts: ${texts.length} paragraphs, ${texts.reduce((sum, text) => sum + text.length, 0)} characters`)
const HEB = '[\\u05d0-\\u05ea]'
const SPEED = ['שבת', '\\bשבת\\b', '\\bשבת', 'שבת\\b', 'ש[בפ]ת', 'שבת|שלום|תורה', 'שבת.*תורה', '(ש)(בת)', `${HEB}+`, `(${HEB}*)שבת(${HEB}*)`, '\\bה\\w+', '\\w+', '\\b\\w+\\b', '\\b[א-ת]{3}\\b', '\\d+', '\\bה[א-ת]*ת\\b']
fs.writeFileSync(path.join(out, 'speed.txt'), SPEED.map(quoted).join('\n'))
// Monaco matches with this engine and this loop; its words are JavaScript's, so \b is written out as in a pattern that means the same
const jsWords = (source) => source.replace(/\\b/g, '(?:(?<=[א-ת])(?![א-ת])|(?<![א-ת])(?=[א-ת]))').replace(/\\w/g, HEB)
for (const source of SPEED) {
  const times = []
  let found = 0
  for (let round = 0; round < 3; round++) {
    const regex = new RegExp(jsWords(source), 'gu'), began = performance.now()
    found = 0
    for (const text of texts) found += matchesOf(regex, text, Infinity).length
    times.push(performance.now() - began)
  }
  console.log(`SPEED js ${source.padEnd(34)} ${Math.min(...times).toFixed(0).padStart(6)} ms, ${found} found`)
}
