// The corpus laid out by two trees side by side in one browser, on this machine: page starts, and letters on no page and on two, document by document.
//   PAGED_VIEW_BROWSER=<chrome-headless-shell> node playwright/layoutBeside.mjs <other tree, e.g. a worktree of master> <folder for the logs> [--corpus <list>] [--shards 2] [--again: compares the logs of an earlier run]
// The other tree needs a built FastDocView.DevServer and paged-view/node_modules (links do). Prints DIFF (other page starts), LETTERS (the same ones, other letters) and, last, WORSE: the
// documents with more letters lost or twice than the other tree, or a page the layout had to end by itself; exit 1 where there is one. A document that is not laid out within
// PAGED_GOLDEN_TIMEOUT (90 s here) has no result: UNTOLD. About 12 minutes for the 931 on four processors; each side by itself is layoutGolden.mjs.
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'

const here = path.dirname(fileURLToPath(import.meta.url)), argv = process.argv.slice(2)
const option = (name, other) => { const i = argv.indexOf(name); return i >= 0 ? argv[i + 1] : other }
const [other, logs] = argv, corpus = option('--corpus', path.join(here, 'layout-corpus.txt')), shards = Number(option('--shards', 2))
if (!other || !logs) { console.log('usage: layoutBeside.mjs <other tree> <folder for the logs>'); process.exit(2) }
fs.mkdirSync(logs, { recursive: true })
const names = fs.readFileSync(corpus, 'utf8').split(/\r?\n/).map(line => line.split('\t')[0])

/** One side's documents: { starts, letters } by the document's line, and those with a page ended by the layout itself. */
async function side(name, tree, port) {
  const texts = await Promise.all(Array.from({ length: shards }, (_, shard) => new Promise(resolve => {
    const own = port + shard * 4, log = path.join(logs, `${name}-${shard}.log`)
    if (argv.includes('--again')) { resolve(fs.readFileSync(log, 'utf8')); return }
    const out = fs.openSync(log, 'w')
    spawn('node', [path.join(here, 'layoutGolden.mjs'), corpus, '--shard', `${shard}/${shards}`, '--tree', path.resolve(tree), '--record', path.join(logs, `${name}-${shard}.starts`), '--letters', path.join(logs, `${name}-${shard}.letters`)], {
      stdio: ['ignore', out, out], env: { PAGED_GOLDEN_TIMEOUT: '90', ...process.env, FASTDOCVIEW_DEV_URL: `http://127.0.0.1:${own}`, PAGED_VIEW_DEMO_PORT: String(own + 1000) },
    }).on('exit', () => resolve(fs.readFileSync(log, 'utf8')))
  })))
  const starts = new Map(), letters = new Map(), ended = new Set()
  for (const text of texts) for (const line of text.split('\n')) {
    let match = /^GOLDEN (\d+) (.*)/.exec(line)
    if (match) starts.set(Number(match[1]), match[2].trim())
    match = /^LETTERS (\d+) seen=\d+ lost=(\d+) twice=(\d+)/.exec(line)
    if (match) letters.set(Number(match[1]), [Number(match[2]), Number(match[3])])
  }
  for (const text of texts) { let at = 0; for (const line of text.split('\n')) { const match = /^STATS (\d+)/.exec(line); if (match) at = Number(match[1]); if (line.includes('[paged] endless')) ended.add(at) } }
  return { starts, letters, ended }
}
const [before, now] = await Promise.all([side('other', other, 5830), side('this', path.resolve(here, '../..'), 5860)])
const all = [...new Set([...before.starts.keys(), ...now.starts.keys()])].sort((a, b) => a - b), sum = one => [0, 1].map(i => [...one.letters.values()].reduce((total, counts) => total + counts[i], 0)).join(' lost, ') + ' twice'
const worse = []
let same = 0
for (const i of all) {
  const [a, b] = [before, now].map(one => one.starts.get(i)), [had, has] = [before, now].map(one => one.letters.get(i))
  if (a === undefined || b === undefined || !a.startsWith('complete ') || !b.startsWith('complete ')) { if (a !== b) console.log(`UNTOLD ${i} ${names[i - 1]}: ${a?.slice(0, 60)} | ${b?.slice(0, 60)}`); else same++; continue }
  if (a === b) same++
  else {
    const [from, to] = [a, b].map(text => text.split(' ').slice(1)), at = to.findIndex((page, k) => page !== from[k])
    console.log(`DIFF ${i} ${names[i - 1]}: ${from.length} -> ${to.length} pages, page ${(at < 0 ? to.length : at) + 1}: ${from[at < 0 ? to.length : at]} -> ${to[at] ?? 'none'}, letters ${had} -> ${has}`)
  }
  if (a === b && String(had) !== String(has)) console.log(`LETTERS ${i} ${names[i - 1]}: ${had} -> ${has}`)
  if (had && has && (has[0] > had[0] || has[1] > had[1])) worse.push(`${i} ${names[i - 1]} ${had} -> ${has}`)
  if (now.ended.has(i) && !before.ended.has(i)) worse.push(`${i} ${names[i - 1]} a page without end`)
}
console.log(`${all.length} documents, ${same} the same; letters ${sum(before)} -> ${sum(now)}`)
for (const one of worse) console.log(`WORSE ${one}`)
process.exit(worse.length > 0 || all.length === 0 ? 1 : 0)
