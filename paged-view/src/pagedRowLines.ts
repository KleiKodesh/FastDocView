/**
 * The line two rows of a table share. A row of a .doc or .rtf table is a block and a table of its own and draws its lines over and under it, so where two rows meet there were two. LibreOffice draws one,
 * as wide as the wider of the two (tabfrm.cxx, collapsing borders: SwRowFrame::GetTopMarginForLowers, GetBottomLineSize), and a row that begins or ends a page keeps its own line there. Here the row
 * below goes up over the line above it: the margin is under the row above, so a page that begins with the row below has none of it.
 */

/** The widest line over and under a row, pt (WordRowLines.cs --row-lines); null: no such row. */
export function rowLines(html: string | undefined): { over: number; under: number } | null {
  const said = html && /^\s*<table class="table-row"[^>]*[";]--row-lines:([\d.]+) ([\d.]+);/.exec(html)
  return said ? { over: Number(said[1]), under: Number(said[2]) } : null
}

/** A line's width as the browser lays it out, px: whole device pixels, rounded down, one at least. */
const lineWidth = (points: number, pixelRatio: number) => points > 0 ? Math.max(1, Math.floor(points * 96 / 72 * pixelRatio)) / pixelRatio : 0

/** How far a row goes up over the one above it, px. */
export const sharedLine = (above: { under: number } | null, below: { over: number } | null, pixelRatio: number): number =>
  above && below ? lineWidth(Math.min(above.under, below.over), pixelRatio) : 0

/** The row `above` with that much of its lower line under the next row. */
export const shareLine = (above: HTMLElement, shared: number): void => { above.style.marginBottom = shared > 0 ? `${-shared}px` : '' }

/** The rows of a header or footer, which stand beside each other. (A note of a .doc or .rtf draws no table yet.) */
export function shareLinesWithin(story: HTMLElement): void {
  const pixelRatio = story.ownerDocument.defaultView?.devicePixelRatio ?? 1
  const linesOf = (row: Element) => { const said = /^([\d.]+) ([\d.]+)$/.exec((row as HTMLElement).style.getPropertyValue('--row-lines').trim()); return said ? { over: Number(said[1]), under: Number(said[2]) } : null }
  for (const row of story.querySelectorAll('table.table-row + table.table-row')) {
    const above = row.previousElementSibling as HTMLElement
    shareLine(above, sharedLine(linesOf(above), linesOf(row), pixelRatio))
  }
}
