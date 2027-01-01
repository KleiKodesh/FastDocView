import { spanJoints } from './pagedFlow'
import { lowerCells, MERGED_BASE, MERGED_NEED, MERGED_ROW, NOTHING_LEFT, RAISED, RAISED_BY, rowsOf } from './pagedCutRow'

// The heights of rows tied by merged cells that begin or end in different rows (NOTES.md, "Rows tied by a cell merged down").

/** `rows`: those merged cells make higher than they are of themselves, and how high (px); `bases`: each of the rows tied with them, with nothing in the merged cells; `needs`: what each merged cell of these needs over its own. `table`: which of the block's. */
export interface RowHeights {
  rows: readonly (readonly [table: number, row: number, height: number])[]
  bases: readonly (readonly [table: number, row: number, height: number])[]
  needs: readonly (readonly [table: number, row: number, cell: number, need: number])[]
}

interface Merge { cell: HTMLTableCellElement; first: number; last: number }

/** The merged cells of the rows from one joint to the next, where not all of them go from the first to the last of those rows. */
function mergesAcross(rows: readonly HTMLTableRowElement[]): { first: number; end: number; merges: Merge[] }[] {
  const joints = spanJoints(rows), groups = []
  for (let first = 0, end; first < rows.length; first = end) {
    for (end = first + 1; end < rows.length && !joints[end];) end++
    if (end - first < 3) continue
    const merges: Merge[] = []
    for (let at = first; at < end; at++) for (const cell of rows[at]!.cells) if (cell.rowSpan !== 1) merges.push({ cell, first: at, last: cell.rowSpan === 0 ? end - 1 : Math.min(end, at + cell.rowSpan) - 1 })
    if (merges.some(merge => merge.last > merge.first && (merge.first > first || merge.last < end - 1))) groups.push({ first, end, merges })
  }
  return groups
}

/**
 * Whether a block has a merge that begins or ends among the rows another one ties (WordRowsUnderMerge.cs marks that row), in a table of it or in one in a cell: the browser gives what the other needs to the row it begins
 * in, or shares it between the last rows of both (Blink table_layout_utils.cc DistributeExcessBlockSizeToRows, steps 2 and 3).
 */
export const hasMergesAcross = (html: string): boolean => html.includes(' data-merge-across')

const setHeight = (row: HTMLTableRowElement, height: number) => { row.style.height = `${height}px` }

/**
 * What a merged cell needs over its rows goes to the last of them: LibreOffice tabfrm.cxx lcl_CalcMinRowHeight (row span -1: the cell less the rows above), and Word 16. Measured in `block`, laid out whole and in no columns, whose rows
 * have those heights afterwards: once with nothing in the merged cells, and once for each of them, those that share no row together. A table in a cell before the one around it.
 */
export function measureRowHeights(block: HTMLElement, perPixel: number): RowHeights {
  const found: [number, number, number][] = [], bases: [number, number, number][] = [], needed: [number, number, number, number][] = [], heightOf = (row: Element) => row.getBoundingClientRect().height / perPixel
  for (const [number, table] of [...[...block.querySelectorAll('table')].entries()].reverse()) {
    const rows = rowsOf(table), groups = mergesAcross(rows)
    if (groups.length === 0) continue
    const empty = ({ cell }: Merge) => { cell.classList.add(RAISED); cell.style.setProperty(RAISED_BY, `${NOTHING_LEFT}px`) }
    /** Merges of which no two share a row. */
    const rounds: Merge[][] = []
    for (const merge of groups.flatMap(group => group.merges)) {
      const round = rounds.find(one => one.at(-1)!.last < merge.first)
      if (round) round.push(merge); else rounds.push([merge])
      empty(merge)
    }
    const heights = new Map<number, number>(), needs = new Map<Merge, number>()
    for (const { first, end } of groups) for (let i = first; i < end; i++) { heights.set(i, heightOf(rows[i]!)); bases.push([number, i, Math.round(heights.get(i)! * 64) / 64]) }
    for (const round of rounds) {
      for (const { cell } of round) cell.style.setProperty(RAISED_BY, '0px')
      for (const merge of round) needs.set(merge, rows.slice(merge.first, merge.last + 1).reduce((sum, row) => sum + heightOf(row), 0))
      round.forEach(empty)
    }
    lowerCells(table)
    /** In the steps of the browser's layout: a hair less than the cell needs, and it makes up for it elsewhere. */
    const toStep = (height: number) => Math.ceil(height * 64 - 0.01) / 64
    for (const merge of groups.flatMap(group => group.merges).sort((a, b) => a.last - b.last)) {
      let more = needs.get(merge)!
      for (let i = merge.first; i <= merge.last; i++) more -= heights.get(i)!
      if (more > 0.01) heights.set(merge.last, heights.get(merge.last)! + more)
      else continue
      const height = toStep(heights.get(merge.last)!), known = found.find(one => one[0] === number && one[1] === merge.last)
      if (known) known[2] = height; else found.push([number, merge.last, height])
      setHeight(rows[merge.last]!, height)
    }
    for (const [{ cell, first }, need] of needs) needed.push([number, first, cell.cellIndex, need])
  }
  return { rows: found, bases, needs: needed }
}

/** The rows of `block` as measureRowHeights found them in a block of the same text and width. */
export function holdRowHeights(block: HTMLElement, { rows: heights, bases, needs }: RowHeights): void {
  const tables = block.querySelectorAll('table'), rows = new Map<number, HTMLTableRowElement[]>()
  const rowOf = (table: number, row: number) => { if (!rows.has(table)) rows.set(table, rowsOf(tables[table]!)); return rows.get(table)![row]! }
  for (const [table, row, height] of bases) rowOf(table, row).setAttribute(MERGED_BASE, String(height))
  for (const [table, row, cell, need] of needs) rowOf(table, row).cells[cell]!.setAttribute(MERGED_NEED, String(need))
  for (const [table, row, height] of heights) {
    const one = rowOf(table, row)
    one.setAttribute(MERGED_ROW, one.style.height)
    setHeight(one, height)
  }
}
