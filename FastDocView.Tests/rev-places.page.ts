// The page's engine beside the service's places (RevPlaces.cs's file), not to be landed: copied to the app's src/features/fast-doc-view/tmpPlaces.test.ts and run by PLACES=<file> npx vitest run <it>.
import { readFileSync } from 'node:fs'
import { expect, it } from 'vitest'
import { parseSearch } from './vsCodeFind'
import { JoinedBlocks, matchesInBlock, nextInBlock, samePlace, type FindMatch, type JoinedBlock } from './vsCodeFindPlaces'
it('page and service', () => {
  let docs = 0, same = 0, places = 0, steps = 0; const bad: Record<string, number> = {}; const shown: string[] = []
  const flat = (m: FindMatch[]) => m.flatMap((x) => [x.start.block, x.start.offset, x.end.block, x.end.offset])
  const fault = (k: string, t: string) => { bad[k] = (bad[k] ?? 0) + 1; if (shown.length < 6) shown.push(k + ' ' + t.slice(0, 700)) }
  for (const line of readFileSync(process.env.PLACES!, 'utf8').trim().split('\n')) { const d = JSON.parse(line); docs++
    for (const [e, q] of Object.entries(d.q as Record<string, number[]>)) {
      const search = parseSearch({ query: e, isRegex: true, matchCase: true, wholeWord: false })!
      const blocks: JoinedBlock[] = d.texts.map((text: string | null, i: number) => ({ text, marks: d.marks[i], edges: d.edges[i] }))
      const joined = new JoinedBlocks(search, 0); if (search.multiline) blocks.forEach((b) => joined.add(b))
      const list = search.multiline ? joined.matches(false, Infinity) : blocks.flatMap((b, i) => matchesInBlock(search, i, b, 0, Infinity, false, Infinity))
      const next = ({ block, offset }: { block: number; offset: number }): FindMatch | null => {
        if (search.multiline) return joined.next({ block, offset })
        for (let b = block; b < blocks.length; b++) { const m = nextInBlock(search, b, blocks[b]!, b === block ? offset : 0, Infinity); if (m) return m }
        return null }
      if (JSON.stringify(flat(list)) !== JSON.stringify(q)) fault('list /' + e + '/', d.name + ' ' + flat(list) + ' | ' + q); else same++
      places += list.length
      // from each match's end the next one of the list (from an empty one: a place on)
      list.forEach((m, i) => { if (i + 1 >= list.length) return; steps++; const from = !samePlace(m.start, m.end) ? m.end : m.end.offset < (d.texts[m.end.block]?.length ?? 0) ? { ...m.end, offset: m.end.offset + 1 } : { block: m.end.block + 1, offset: 0 }
        if (JSON.stringify(flat([next(from)!])) !== JSON.stringify(flat([list[i + 1]!]))) fault('next /' + e + '/', d.name + ' ' + i + ' ' + JSON.stringify([from, list[i + 1]!.start, next(from), d.texts, d.marks])) }) } }
  console.log(JSON.stringify({ docs, same, places, steps, bad, shown }, null, 1)); expect(shown.filter((s) => !s.startsWith('next /a?/'))).toEqual([])
}, 600_000)
