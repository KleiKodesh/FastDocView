import type { PagedBlock, PagedDocumentSource } from './pagedDocumentSource'

/**
 * A bounded cache of rendered block HTML (least recently used out), filled by windows: a request for a range fetches only the
 * missing blocks, in batches of at most `batchBlocks`, and joins requests already in flight. Never holds the document.
 */
export class PagedBlockCache {
  private readonly entries = new Map<number, PagedBlock>()
  private readonly pending = new Map<number, Promise<void>>()

  constructor(
    private readonly source: PagedDocumentSource,
    private readonly capacity = 4000,
    private readonly batchBlocks = 200,
  ) {}

  /** Block `index` if cached (refreshes its age), else undefined. */
  peek(index: number): PagedBlock | undefined {
    const block = this.entries.get(index)
    if (block !== undefined) { this.entries.delete(index); this.entries.set(index, block) }
    return block
  }

  /** True when every block of [first, first + count) is cached. */
  has(first: number, count: number): boolean {
    for (let i = first; i < first + count; i++) if (!this.entries.has(i)) return false
    return true
  }

  /** Blocks [first, first + count) (clamped to the known blocks), fetched where missing. */
  async get(first: number, count: number): Promise<PagedBlock[]> {
    const end = Math.min(first + count, this.source.knownBlockCount())
    const waits: Promise<void>[] = []
    let missingStart = -1
    for (let i = first; i <= end; i++) {
      const isMissing = i < end && !this.entries.has(i) && !this.pending.has(i)
      if (i < end && this.pending.has(i)) waits.push(this.pending.get(i)!)
      if (isMissing && missingStart < 0) missingStart = i
      if ((!isMissing || i - missingStart >= this.batchBlocks) && missingStart >= 0) {
        waits.push(this.fetch(missingStart, i - missingStart))
        missingStart = isMissing ? i : -1
      }
    }
    await Promise.all(waits)
    const result: PagedBlock[] = []
    for (let i = first; i < end; i++) {
      const block = this.peek(i)
      if (!block) throw new Error(`block ${i} was not delivered`)       // never measure a block as empty
      result.push(block)
    }
    return result
  }

  private fetch(first: number, count: number): Promise<void> {
    const request = this.source.renderBlocks(first, count).then(blocks => {
      for (const block of blocks) this.entries.set(block.index, block)
      while (this.entries.size > this.capacity) this.entries.delete(this.entries.keys().next().value as number)
    }).finally(() => { for (let i = first; i < first + count; i++) this.pending.delete(i) })
    for (let i = first; i < first + count; i++) this.pending.set(i, request)
    return request
  }
}
