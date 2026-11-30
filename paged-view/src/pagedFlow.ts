import type { PagedSection } from './pagedDocumentSource'
import { sectionColumns, sectionIndexAt, startsNewPage } from './pagedGeometry'

/**
 * Where a page starts: a block, the text offset in it (UTF-16 units of its text nodes in DOM order; 0 = the block's start;
 * >= LEAF_OFFSET_BASE = a leaf element without text, e.g. a picture), and y0 = how far the block's first line on this page
 * sits below the block's top when the block is laid out whole at the page's text width (CSS px). A page shows its blocks
 * from `block` on, the first one pulled up by y0, so the page's first line is at the top. Pure data: two starts are the
 * same page start when block and offset are equal.
 */
export interface PageStart {
  block: number
  offset: number
  y0: number
}

export const LEAF_OFFSET_BASE = 1_000_000_000

export const sameStart = (a: PageStart, b: PageStart) => a.block === b.block && a.offset === b.offset
export const compareStarts = (a: PageStart, b: PageStart) => a.block !== b.block ? a.block - b.block : a.offset - b.offset
export const blockStart = (block: number): PageStart => ({ block, offset: 0, y0: 0 })

/**
 * The CSS of a paged flow: the pagination attributes of docs/paged-view/PAGINATION-CONTRACT.md mapped to CSS fragmentation,
 * Chromium deciding every break (orphans / widows / avoid / row splitting - docs/paged-view/research-chromium-multicol.md).
 * A page break is `break-before: column`: Chromium ignores `break-before: page` inside multicol.
 */
export const PAGED_FLOW_CSS = `
.paged-block { display: flow-root; }
.paged-block .page-break { display: block; break-before: column; height: 0; margin: 0; border: 0; padding: 0; }
.paged-block .column-break { display: block; break-before: column; height: 0; margin: 0; border: 0; padding: 0; }
.paged-block hr.section-break { display: none; }
.paged-block [data-page-break-before], .paged-new-page, .paged-break-before { break-before: column; }
.paged-block [data-page-break-before]::before { display: none; }
.paged-block [data-keep-next], .paged-keep-next { break-after: avoid; break-inside: avoid; }
.paged-block [data-keep-lines], .paged-keep-lines { break-inside: avoid; }
.paged-block [data-widow-control="0"] { orphans: 1; widows: 1; }
.paged-block tr[data-cant-split] { break-inside: avoid; }
.paged-columns { column-fill: balance; }
.paged-columns.paged-columns-unbalanced { column-fill: auto; }
`

/** The text width a block inside a section's columns lays out at. */
export function innerWidth(section: PagedSection, bodyWidth: number, isLastSection: boolean): number {
  const columns = sectionColumns(section, isLastSection)
  return columns.count <= 1 ? bodyWidth : (bodyWidth - columns.gap * (columns.count - 1)) / columns.count
}

/**
 * Builds the flow of blocks [items] into `container`: one `.paged-block.word-document` per block, a section that starts a
 * new page breaks before its first block, consecutive blocks of a section with columns go into one nested multicol wrapper
 * (Word's continuous section: balanced at its end - research-chromium-multicol.md §4). The first block is pulled up by
 * start.y0. The measurer and every displayed page build their flow with this one function, so a page shows exactly what
 * was measured.
 */
export function buildFlow(container: HTMLElement, items: { index: number; html: string }[], sections: PagedSection[], start: PageStart): void {
  container.textContent = ''
  let columnsWrapper: HTMLElement | null = null
  let columnsSection = -1
  for (const item of items) {
    const sectionIndex = sectionIndexAt(sections, item.index)
    const section = sections[sectionIndex]
    const block = document.createElement('div')
    block.className = 'paged-block word-document'
    block.dataset.block = String(item.index)
    block.innerHTML = item.html
    const root = block.firstElementChild
    if (root) {
      if (root.hasAttribute('data-keep-next')) block.classList.add('paged-keep-next')
      if (root.hasAttribute('data-keep-lines')) block.classList.add('paged-keep-lines')
      if (root.hasAttribute('data-page-break-before') && item.index !== start.block) block.classList.add('paged-break-before')
    }
    const isSectionStart = sectionIndex > 0 && section.firstBlockIndex === item.index && item.index !== start.block
    const breaksPage = isSectionStart && startsNewPage(section)
    if (item.index === start.block && start.y0 > 0) block.style.marginTop = `${-start.y0}px`

    if (section.columnCount > 1) {
      if (!columnsWrapper || columnsSection !== sectionIndex) {
        // balanced only when the section's end is in this flow: a flow that stops inside the section (a pass, a page) must not
        // balance what it holds - the measurer and the page would balance different content
        const sectionEnd = sections[sectionIndex + 1]?.firstBlockIndex ?? Number.MAX_SAFE_INTEGER
        const holdsEnd = items[items.length - 1].index >= sectionEnd - 1
        const columns = sectionColumns(section, sectionIndex === sections.length - 1 || !holdsEnd)
        columnsWrapper = document.createElement('div')
        columnsWrapper.className = 'paged-columns' + (columns.isBalanced ? '' : ' paged-columns-unbalanced') + (breaksPage ? ' paged-new-page' : '')
        columnsWrapper.dir = columns.isRightToLeft ? 'rtl' : 'ltr'
        columnsWrapper.style.columnCount = String(columns.count)
        columnsWrapper.style.columnGap = `${columns.gap}px`
        if (columns.hasSeparator) columnsWrapper.style.columnRule = '1px solid currentColor'
        columnsSection = sectionIndex
        container.appendChild(columnsWrapper)
      }
      columnsWrapper.appendChild(block)
    } else {
      columnsWrapper = null
      columnsSection = -1
      if (breaksPage) block.classList.add('paged-new-page')
      container.appendChild(block)
    }
  }
}
