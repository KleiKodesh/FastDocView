import type { PagedRowsChange, PagedView, PagedViewport } from '../src'

/**
 * The demo's scroller for a PagedView (an app gives its own: the KitveiHakodesh app its WindowedScroller): every row an
 * element in one scroll box, the rows near the window drawn (an IntersectionObserver attaches and detaches them).
 * Plain on purpose - a test rig, not a windowed list.
 */
export function createDemoViewport(scrollBox: HTMLElement, view: () => PagedView | null): PagedViewport & { dispose(): void } {
  const document = scrollBox.ownerDocument
  const content = document.createElement('div')
  scrollBox.replaceChildren(content)
  const rows: HTMLElement[] = []
  /** Each row's size, as told (rowsChanged, rowsReplaced). */
  let sizes: number[] = []
  const observer = new IntersectionObserver(entries => {
    const pages = view()
    if (!pages) return
    for (const entry of entries) {
      const element = entry.target as HTMLElement
      if (entry.isIntersecting) pages.attachRow(rows.indexOf(element), element)
      else pages.detachRow(element)
    }
  }, { root: scrollBox, rootMargin: '100%' })
  let isHorizontal = false, isRightToLeft = false

  const sync = () => {
    const pages = view()
    if (!pages) return
    const arrangement = pages.arrangement()
    isHorizontal = arrangement.axis === 'horizontal'
    isRightToLeft = arrangement.isRightToLeft
    // (only when it changes: set again it computes the style of all that is in the box, the table being measured too)
    const direction = isRightToLeft ? 'rtl' : 'ltr'
    if (scrollBox.dir !== direction) scrollBox.dir = direction
    scrollBox.style.scrollSnapType = arrangement.snap ? 'y proximity' : ''
    content.style.display = isHorizontal ? 'flex' : 'block'
    content.style.width = isHorizontal ? 'max-content' : ''
    content.style.alignItems = 'flex-start'
    while (rows.length > sizes.length) { const row = rows.pop()!; observer.unobserve(row); pages.detachRow(row); row.remove() }
    while (rows.length < sizes.length) {
      const row = document.createElement('div')
      if (arrangement.snap) row.style.scrollSnapAlign = 'start'
      rows.push(row); content.appendChild(row); observer.observe(row)
    }
    rows.forEach((row, index) => {
      if (isHorizontal) row.style.width = `${sizes[index]}px`
      else row.style.height = `${sizes[index]}px`
    })
  }

  const rowStart = (row: HTMLElement) => isHorizontal
    ? (isRightToLeft ? content.offsetWidth - row.offsetLeft - row.offsetWidth : row.offsetLeft) : row.offsetTop
  const scrolled = () => isHorizontal ? Math.abs(scrollBox.scrollLeft) : scrollBox.scrollTop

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
      return true
    },
    isRowShown: row => !!rows[row]?.firstElementChild,
    scrollAcross(left) { if (!isHorizontal) scrollBox.scrollLeft = left },
    rowsChanged(change: PagedRowsChange) {
      for (const { at, removed, added } of change.sizes) sizes = [...sizes.slice(0, at), ...added, ...sizes.slice(at + removed)]
      sync()
      const pages = view()
      rows.forEach((row, index) => { if (row.firstElementChild) pages?.attachRow(index, row) })
    },
    rowsReplaced(start, whole) {
      sizes = whole
      const pages = view()
      for (const row of rows.splice(0)) { observer.unobserve(row); pages?.detachRow(row) }
      content.replaceChildren()
      sync()
      void this.showRow(start.row, start.offset)
    },
    dispose() { observer.disconnect(); content.remove() },
  }
}
