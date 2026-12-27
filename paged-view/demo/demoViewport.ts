import type { PagedView, PagedViewport } from '../src'

/**
 * The demo's scroller for a PagedView (an app gives its own: the KitveiHakodesh app its WindowedScroller): every row an
 * element in one scroll box, the rows near the window drawn (an IntersectionObserver attaches and detaches them).
 * Plain on purpose - a test rig, not a windowed list.
 */
export function createDemoViewport(scrollBox: HTMLElement, view: () => PagedView | null): PagedViewport & { dispose(): void } {
  const document = scrollBox.ownerDocument
  const content = document.createElement('div')
  scrollBox.replaceChildren(content)
  scrollBox.style.overflowAnchor = 'none'                       // the view and rowsChanged say where the scroll goes
  const rows: HTMLElement[] = []
  /** Each row's size, as told (rowsChanged, rowsReplaced). */
  let sizes: number[] = []
  // the rows near the window now: only these hold pages (a detached row keeps its empty layer element, so having a child does
  // not tell it is shown) - as VS Code's view layer draws only the lines of the viewport (viewLayer.ts RenderedLinesCollection)
  const near = new Set<HTMLElement>()
  const observer = new IntersectionObserver(entries => {
    const pages = view()
    for (const entry of entries) {
      const element = entry.target as HTMLElement
      // a row taken out since the entry was queued (rowsReplaced, fewer rows): not a row of this view any more
      if (!rows.includes(element)) { near.delete(element); continue }
      if (entry.isIntersecting) { near.add(element); pages?.attachRow(rows.indexOf(element), element) }
      else { near.delete(element); pages?.detachRow(element) }
    }
  }, { root: scrollBox, rootMargin: '100%' })
  let isHorizontal = false, isRightToLeft = false

  const newRow = (before: HTMLElement | null) => {
    const row = document.createElement('div')
    content.insertBefore(row, before)
    observer.observe(row)
    return row
  }

  const sync = () => {
    const pages = view()
    if (!pages) return
    const arrangement = pages.arrangement()
    isHorizontal = arrangement.axis === 'horizontal'
    isRightToLeft = arrangement.isRightToLeft
    // (written again, the same direction has the style of every page read again)
    if (scrollBox.dir !== (isRightToLeft ? 'rtl' : 'ltr')) scrollBox.dir = isRightToLeft ? 'rtl' : 'ltr'
    scrollBox.style.scrollSnapType = arrangement.snap ? 'y proximity' : ''
    content.style.display = isHorizontal ? 'flex' : 'block'
    content.style.width = isHorizontal ? 'max-content' : ''
    content.style.alignItems = 'flex-start'
    while (rows.length > sizes.length) { const row = rows.pop()!; observer.unobserve(row); near.delete(row); pages.detachRow(row); row.remove() }
    while (rows.length < sizes.length) rows.push(newRow(null))
    for (const row of rows) row.style.scrollSnapAlign = arrangement.snap ? 'start' : ''
    rows.forEach((row, index) => {
      if (isHorizontal) row.style.width = `${sizes[index]}px`
      else row.style.height = `${sizes[index]}px`
    })
  }

  const rowStart = (row: HTMLElement) => isHorizontal
    ? (isRightToLeft ? content.offsetLeft + content.offsetWidth - row.offsetLeft - row.offsetWidth : row.offsetLeft) : row.offsetTop
  const scrolled = () => isHorizontal ? Math.abs(scrollBox.scrollLeft) : scrollBox.scrollTop

  /** The rows in view and near it hold their pages at once: the observer tells of them a frame later. */
  const attachShown = () => {
    const start = scrolled(), length = isHorizontal ? scrollBox.clientWidth : scrollBox.clientHeight, pages = view()
    for (const [index, row] of rows.entries()) {
      const top = rowStart(row), size = isHorizontal ? row.offsetWidth : row.offsetHeight
      if (top > start + length) break
      if (top + size > start && !near.has(row)) { near.add(row); pages?.attachRow(index, row) }
    }
  }

  return {
    firstVisible() {
      if (rows.length === 0) return null
      const at = scrolled()
      let low = 0, high = rows.length - 1, found = 0
      while (low <= high) {
        const middle = (low + high) >> 1
        if (rowStart(rows[middle]!) <= at) { found = middle; low = middle + 1 } else high = middle - 1
      }
      return { row: found, offset: at - rowStart(rows[found]!) }
    },
    size: () => ({ width: scrollBox.clientWidth, height: scrollBox.clientHeight }),
    async showRow(row, offset) {
      const element = rows[row]
      if (!element) return false
      const position = rowStart(element) + offset
      if (isHorizontal) scrollBox.scrollLeft = isRightToLeft ? -position : position
      else scrollBox.scrollTop = position
      attachShown()
      return true
    },
    isRowShown: row => !!rows[row] && near.has(rows[row]!),
    nudge(px) {
      if (isHorizontal) scrollBox.scrollLeft += isRightToLeft ? -px : px
      else scrollBox.scrollTop += px
      attachShown()
    },
    scrollAcross(left) { if (!isHorizontal) scrollBox.scrollLeft = left },
    rowsChanged(change) {
      const at = this.firstVisible(), held = at ? rows[at.row]! : null, sizeBefore = at ? sizes[at.row]! : 0
      for (const { at, removed, added } of change.sizes) sizes = [...sizes.slice(0, at), ...added, ...sizes.slice(at + removed)]
      // the rows after the change keep their elements, and the first row in view its place while it is not one of the replaced, as in
      // the app's scroller (WindowedScroller.vue replaceRows)
      for (const row of rows.splice(change.at, change.removed)) { observer.unobserve(row); near.delete(row); view()?.detachRow(row); row.remove() }
      const next = rows[change.at] ?? null
      rows.splice(change.at, 0, ...Array.from({ length: change.inserted }, () => newRow(next)))
      sync()
      // (sideways the part of a row that is out of view, when the row gets another size: useWindowedScrollerWindow.ts holdAnchor)
      if (at && held && rows.includes(held)) void this.showRow(rows.indexOf(held), isHorizontal && sizeBefore > 0 ? Math.round(at.offset * sizes[rows.indexOf(held)]! / sizeBefore) : at.offset)
      const pages = view()
      rows.forEach((row, index) => { if (near.has(row)) pages?.attachRow(index, row) })
      attachShown()
    },
    // a frame at the latest, as the app's scroller (WindowedScroller.vue whenUpdated)
    // (whileRowsSettle: a check's scroll in that time, stableViewCheck.mjs)
    rowsSettled: () => new Promise<void>(resolve => {
      (globalThis as { __whileRowsSettle?: () => void }).__whileRowsSettle?.()
      requestAnimationFrame(() => resolve())
    }),
    rowsReplaced(start, whole) {
      sizes = whole
      const pages = view()
      for (const row of rows.splice(0)) { observer.unobserve(row); pages?.detachRow(row) }
      near.clear()
      content.replaceChildren()
      sync()
      void this.showRow(start.row, start.offset)
    },
    dispose() { observer.disconnect(); near.clear(); content.remove() },
  }
}
