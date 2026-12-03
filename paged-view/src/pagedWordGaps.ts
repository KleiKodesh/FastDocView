// How loose a paragraph's lines are set: the widest space between two words of one line. Used where word spaces are opened
// to gain a line (levelling columns): an opening that leaves a justified line of a few words spread across the column is
// not taken.

/** Above this (see widestWordGap) a line reads as words spread apart, not as a justified line. */
export const LOOSE_WORD_GAP = 1.2

/**
 * The widest space between two neighbouring words on one line of `paragraph`, in word heights (a plain space is about 0.2,
 * a justified line of a narrow column up to about 1). `columnOf` tells the column a word's box lies in: lines of two columns can sit at the
 * same height.
 */
export function widestWordGap(paragraph: HTMLElement, columnOf: (rect: DOMRect) => number): number {
  const document = paragraph.ownerDocument
  const range = document.createRange()
  const words: { column: number; top: number; bottom: number; left: number; right: number }[] = []
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT)
  for (let text = walker.nextNode() as Text | null; text; text = walker.nextNode() as Text | null) {
    for (const match of text.data.matchAll(/\S+/gu)) {
      range.setStart(text, match.index)
      range.setEnd(text, match.index + match[0].length)
      const rect = range.getBoundingClientRect()
      if (rect.width > 0 && rect.height > 0) words.push({ column: columnOf(rect), top: rect.top, bottom: rect.bottom, left: rect.left, right: rect.right })
    }
  }
  // by column, then down the column
  words.sort((a, b) => a.column - b.column || (a.top + a.bottom) - (b.top + b.bottom))
  let widest = 0
  for (let start = 0; start < words.length;) {
    // one line: the words whose middle lies within the first word's height
    const first = words[start]!
    let end = start + 1
    while (end < words.length && words[end]!.column === first.column && (words[end]!.top + words[end]!.bottom) / 2 < first.bottom) end++
    const line = words.slice(start, end).sort((a, b) => a.left - b.left)
    const height = Math.max(...line.map(word => word.bottom - word.top))
    for (let i = 1; i < line.length; i++) widest = Math.max(widest, (line[i]!.left - line[i - 1]!.right) / height)
    start = end
  }
  return widest
}
