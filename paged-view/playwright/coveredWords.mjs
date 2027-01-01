// What lies over the words of a drawn page. Imported by the checks' pages themselves (`import('/@fs/…')`).

/** Whether a box or a line of the layer that closes cut tables (pagedCutLines.ts) lies over any of a word's `rect`, on page `element`. By places alone, so wherever the page stands. */
export function closingLayerOver(element) {
  const all = [...element.querySelectorAll('.paged-cut-lines > *')].map(one => [one.getBoundingClientRect(), getComputedStyle(one)])
  const boxes = all.filter(([, style]) => style.backgroundColor !== 'rgba(0, 0, 0, 0)').map(([box]) => box), lines = all.map(([box, style]) => ({ box, width: parseFloat(style.borderTopWidth) || 0 })).filter(({ width }) => width > 0)
  return rect => {
    const left = rect.left + 1, right = rect.right - 1, y = (rect.top + rect.bottom) / 2
    return boxes.some(box => right > box.left && left < box.right && y > box.top && y < box.bottom) || lines.some(({ box, width }) => right > box.left && left < box.right && box.top < rect.bottom - 5 && box.top + width > rect.top + 5)
  }
}

/**
 * The words of the tables of a page's body `part` that something else is painted over, asked of the browser at each one's first and last letter and its middle: whatever it is, a cell, a picture, the closing layer's grounds. `holder`: what the page stands in, which is
 * moved through the window for it, a band at a time. Not for a browser that paints rows elsewhere than it tells them (pagedFlow.ts misplacesRows).
 */
export function coveredInTables(part, holder) {
  const area = part.getBoundingClientRect(), from = holder.getBoundingClientRect(), was = holder.style.cssText, words = [], covered = [], range = document.createRange(), walker = document.createTreeWalker(part, NodeFilter.SHOW_TEXT)
  const clip = parseFloat(/inset\(\S+ \S+ ([\d.]+)px/.exec(part.style.clipPath)?.[1] ?? 0)
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const cell = node.parentElement.closest('td, th')
    if (cell) for (const match of node.data.matchAll(/\S+/g)) {
      range.setStart(node, match.index); range.setEnd(node, match.index + match[0].length)
      const rect = range.getBoundingClientRect(), x = (rect.left + rect.right) / 2 - area.left, y = (rect.top + rect.bottom) / 2 - area.top, rest = [...node.parentElement.closest('.paged-cut-rest')?.getClientRects() ?? []].find(one => one.left <= rect.left + 1 && one.right > rect.left)
      if (rect.width > 0 && x > 0 && x < area.width && y > Math.max(0, (rest?.top ?? -Infinity) - area.top) && y < area.height - clip) words.push({ text: match[0], cell, x, y, half: Math.max(0, rect.width / 2 - 2) })
    }
  }
  const grounds = [...part.closest('.paged-page').querySelectorAll('.paged-cut-lines > *')].filter(one => one.style.background !== '')
  for (const one of grounds) one.style.pointerEvents = 'auto'
  let band = -1
  for (const { text, cell, x, y, half } of words.sort((a, b) => a.y - b.y)) {
    if (Math.floor(y / 450) !== band) { band = Math.floor(y / 450); holder.style.cssText = `position:fixed;left:${10 - (area.left - from.left)}px;top:${10 - (area.top - from.top) - band * 450}px;z-index:9999;pointer-events:auto` }
    for (const at of [x - half, x, x + half]) {
      const hit = at > 0 && at < area.width ? document.elementFromPoint(10 + at, 10 + y - band * 450) : cell
      if (!cell.contains(hit)) { covered.push(`${text} (${Math.round(at)}, ${Math.round(y)}) under ${hit?.tagName}.${hit?.className}`); break }
    }
  }
  for (const one of grounds) one.style.pointerEvents = ''
  holder.style.cssText = was
  return covered
}
