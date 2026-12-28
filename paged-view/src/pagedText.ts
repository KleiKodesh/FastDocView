export interface TextRun { node: Text; start: number; end: number }

/** The block's text nodes with their offsets (UTF-16, DOM order). */
export function textNodes(root: HTMLElement): TextRun[] {
  const runs: TextRun[] = []
  const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT)
  let offset = 0
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    const parent = node.parentElement
    if (parent && (parent.tagName === 'STYLE' || parent.tagName === 'SCRIPT')) continue
    if (parent?.closest('.paged-repeated-header')) continue          // header rows repeated over a cut row: not the block's text
    runs.push({ node, start: offset, end: offset + node.data.length })
    offset += node.data.length
  }
  return runs
}

/** The first of `texts` (a block's, in their order) that goes on past `offset`; undefined: none. */
export function runPast(texts: readonly TextRun[], offset: number): TextRun | undefined {
  let low = 0
  for (let high = texts.length; low < high;) { const middle = (low + high) >> 1; if (texts[middle]!.end > offset) high = middle; else low = middle + 1 }
  return texts[low]
}
