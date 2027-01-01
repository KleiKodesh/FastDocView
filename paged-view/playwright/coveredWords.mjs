// What lies over the words of a drawn page. Imported by the checks' pages themselves (`import('/@fs/…')`).

/** Whether a box or a line of the layer that closes cut tables (pagedCutLines.ts) lies over the middle of a word's `rect`, on page `element`. By places alone, so wherever the page stands. */
export function closingLayerOver(element) {
  const all = [...element.querySelectorAll('.paged-cut-lines > *')].map(one => [one.getBoundingClientRect(), getComputedStyle(one)])
  const boxes = all.filter(([, style]) => style.backgroundColor !== 'rgba(0, 0, 0, 0)').map(([box]) => box), lines = all.map(([box, style]) => ({ box, width: parseFloat(style.borderTopWidth) || 0 })).filter(({ width }) => width > 0)
  return rect => {
    const x = (rect.left + rect.right) / 2, y = (rect.top + rect.bottom) / 2
    return boxes.some(box => x > box.left && x < box.right && y > box.top && y < box.bottom) || lines.some(({ box, width }) => x > box.left && x < box.right && box.top < rect.bottom - 5 && box.top + width > rect.top + 5)
  }
}

/**
 * The words of the tables of a page's body `part` that something else is painted over, asked of the browser at each one's middle: whatever it is, a cell, a picture, the closing layer's grounds. `holder`: what the page stands in, which is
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
      if (rect.width > 0 && x > 0 && x < area.width && y > Math.max(0, (rest?.top ?? -Infinity) - area.top) && y < area.height - clip) words.push({ text: match[0], cell, x, y })
    }
  }
  const grounds = [...part.closest('.paged-page').querySelectorAll('.paged-cut-lines > *')].filter(one => one.style.background !== '')
  for (const one of grounds) one.style.pointerEvents = 'auto'
  let band = -1
  for (const { text, cell, x, y } of words.sort((a, b) => a.y - b.y)) {
    if (Math.floor(y / 450) !== band) { band = Math.floor(y / 450); holder.style.cssText = `position:fixed;left:${10 - (area.left - from.left)}px;top:${10 - (area.top - from.top) - band * 450}px;z-index:9999;pointer-events:auto` }
    const hit = document.elementFromPoint(10 + x, 10 + y - band * 450)
    if (!cell.contains(hit)) covered.push(`${text} (${Math.round(x)}, ${Math.round(y)}) under ${hit?.tagName}.${hit?.className}`)
  }
  for (const one of grounds) one.style.pointerEvents = ''
  holder.style.cssText = was
  return covered
}
