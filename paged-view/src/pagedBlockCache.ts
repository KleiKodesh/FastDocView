import type { PagedBlock, PagedDocumentSource } from './pagedDocumentSource'

/** A block the cache was asked for and could not give (dropped by an edit's splice meanwhile): never measured as empty. */
export class BlockNotDeliveredError extends Error {
  constructor(readonly block: number) {
    super(`block ${block} was not delivered`)
    this.name = 'BlockNotDeliveredError'
  }
}

/**
 * A fetch a later edit made pointless: a block the cache could not give (BlockNotDeliveredError), or a source's fetch
 * that says so itself (`staleFetch: true` - the host's document was replaced under it, e.g. by a save that reopened it).
 */
export function isSupersededFetchError(error: unknown): boolean {
  return error instanceof BlockNotDeliveredError || (typeof error === 'object' && error !== null && (error as { staleFetch?: unknown }).staleFetch === true)
}

/** The same HTML, and the same notes: nothing to lay out or draw again. */
function isSameBlock(one: PagedBlock, other: PagedBlock): boolean {
  const notes = one.notes ?? [], others = other.notes ?? []
  return one.html === other.html && notes.length === others.length && notes.every((note, i) => {
    const same = others[i]!
    return note.html === same.html && note.kind === same.kind && note.number === same.number && note.label === same.label
  })
}

/** Blocks kept for the pages on screen at most (far more than a screen of pages holds). */
const MAX_PINNED_BLOCKS = 2000

/**
 * A bounded cache of rendered block HTML (least recently used out), filled by windows: a request for a range fetches only the
 * missing blocks, in batches of at most `batchBlocks`, and joins requests already in flight. Never holds the document.
 * Bounded by the HTML it holds (characters, notes included), not by a block count: short blocks no longer crowd out the
 * blocks near the reader during a whole-document layout (the .doc sample, 3773 pages: 75.7 s, 6.0 s waiting for blocks,
 * against 79-81 s and 6.4-6.6 s with 4000 blocks). The blocks `pinned` names (the pages on screen, their footnotes) are never
 * evicted. An edit's splice drops the fetches under way (old numbering); a dropRange keeps them but does not store what
 * they bring for the dropped blocks (old HTML): those are fetched again when asked.
 */
export class PagedBlockCache {
  /** Fetches of one block per get() before it fails as not delivered (a trim or a drop can take it each time). */
  private static readonly refetchAttempts = 3
  private readonly entries = new Map<number, PagedBlock>()
  private readonly pending = new Map<number, Promise<void>>()
  private characters = 0
  /** Kept entries whose HTML an edit before them may have changed (a list number): read again when asked (doubtFrom). */
  private readonly doubted = new Set<number>()
  /** Above 0: an edit's own layout is under way, doubted entries are taken as they are (its first paint waits for no read). */
  acceptsDoubted = 0

  /** Entries whose number an edit moved, until the host tells that the file holds it (doubtFrom): given as they are, and noted (taken). */
  private readonly moved = new Set<number>()
  /** Doubted or moved entries that a layout or a page took as they were: read again once the file can say (toReadAgain). */
  private taken = new Set<number>()
  /** Doubted entries fetched again by another reader, and different: what was drawn and measured is not what is here now. */
  private corrected = new Set<number>()
  /** Told when there are such blocks (takeCorrected): whoever read them, what is drawn is laid out again. */
  onCorrected: (() => void) | null = null

  private isHere(index: number): boolean { return this.entries.has(index) && (this.acceptsDoubted > 0 || !this.doubted.has(index)) }

  constructor(
    private readonly source: PagedDocumentSource,
    /** HTML characters held at most (~2 bytes each): many screens of pages and the passes around them. */
    private readonly capacityCharacters = 16_000_000,
    private readonly batchBlocks = 200,
    /** Block ranges [first, end) that must stay (the pages shown). */
    private readonly pinned: () => Iterable<readonly [number, number]> = () => [],
  ) {}

  private static sizeOf(block: PagedBlock): number {
    let size = block.html.length
    for (const note of block.notes ?? []) size += note.html.length
    return size
  }

  /** Block `index` if cached (refreshes its age), else undefined. */
  peek(index: number): PagedBlock | undefined {
    const block = this.entries.get(index)
    if (block !== undefined) { this.entries.delete(index); this.entries.set(index, block) }
    return block
  }

  /** True when every block of [first, first + count) is cached. */
  has(first: number, count: number): boolean {
    for (let i = first; i < first + count; i++) if (!this.isHere(i)) return false
    return true
  }

  /** Blocks [first, first + count) (clamped to the known blocks), fetched where missing. */
  async get(first: number, count: number): Promise<PagedBlock[]> {
    const end = Math.min(first + count, this.source.knownBlockCount())
    const waits: Promise<void>[] = []
    let missingStart = -1
    for (let i = first; i <= end; i++) {
      const isMissing = i < end && !this.isHere(i) && !this.pending.has(i)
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
      let block = this.isHere(i) ? this.peek(i) : undefined
      // not here: fetched for another request and trimmed again before this one read it (the cache is full while a whole
      // document is laid out), or brought by a fetch begun before a dropRange of it (not stored, old HTML) - asked again, as
      // this request's own, a few times (a drop can land during the new fetch too)
      for (let attempt = 0; !block && attempt < PagedBlockCache.refetchAttempts; attempt++) {
        if (this.pending.has(i)) await this.pending.get(i)
        else await this.fetch(i, Math.min(this.batchBlocks, end - i))
        block = this.isHere(i) ? this.peek(i) : undefined
      }
      if (!block) throw new BlockNotDeliveredError(i)       // never measure a block as empty
      this.take(i)
      result.push(block)
    }
    return result
  }

  /**
   * An edit replaced blocks [first, oldLast] by [first, newLast]: those go (read again when asked), the blocks after them stay and
   * move with the numbering. VS Code: viewLayer.ts RenderedLinesCollection.onLinesInserted / onLinesDeleted keep every line after the
   * edit and move only its number; LibreOffice: SwTextNode::SplitContentNode makes one new node, no other frame is made again.
   * What an edit can change in a block after it (its list number) is told apart: doubtFrom. Fetches under way bring the old numbering:
   * they are dropped (asked again when needed).
   */
  splice(first: number, oldLast: number, newLast: number): void {
    this.epoch++
    this.pending.clear()
    this.drops = []
    const delta = newLast - oldLast
    const moved: [number, PagedBlock, boolean][] = []
    for (const [index, block] of this.entries) {
      if (index < first) continue
      const isDoubted = this.doubted.delete(index)
      this.entries.delete(index)
      if (index <= oldLast) { this.characters -= PagedBlockCache.sizeOf(block); continue }
      moved.push([index + delta, block.index === index + delta ? block : { ...block, index: index + delta }, isDoubted])
    }
    if (delta !== 0) for (const index of [...this.moved]) if (index >= first) this.moved.delete(index)
    for (const [index, block, isDoubted] of moved) {
      this.entries.set(index, block)
      if (isDoubted) this.doubted.add(index)
      if (delta !== 0) this.moved.add(index)
    }
    const move = (blocks: Set<number>) => new Set([...blocks].filter(index => index < first || index > oldLast).map(index => index < first ? index : index + delta))
    this.taken = move(this.taken)
    this.corrected = move(this.corrected)
  }

  /** The entries from `first` on may differ from the file: kept, and read again when next asked - by an edit's own layout not even then. */
  doubtFrom(first: number): void {
    for (const index of this.entries.keys()) if (index >= first) this.doubted.add(index)
    this.moved.clear()
  }

  /**
   * The doubted entries to read again, as [first, last] ranges, ascending: those an edit's layout took as they were, and those
   * `isShown`; none that `isLeft`.
   */
  toReadAgain(isShown: (block: number) => boolean, isLeft: (block: number) => boolean): { first: number; last: number }[] {
    const wanted = [...this.doubted].filter(index => (this.taken.has(index) || isShown(index)) && !isLeft(index)).sort((a, b) => a - b)
    const ranges: { first: number; last: number }[] = []
    for (const index of wanted) {
      const end = ranges[ranges.length - 1]
      if (end && end.last === index - 1) end.last = index
      else ranges.push({ first: index, last: index })
    }
    return ranges
  }

  /** Blocks [first, first + count) are drawn as they are here, doubted ones too: those are read again (toReadAgain). */
  drawn(first: number, count: number): void {
    for (let i = first; i < first + count; i++) this.take(i)
  }

  /** Blocks drawn or measured in doubt that another reader fetched since and that differ, ascending; given once. */
  takeCorrected(): number[] {
    const corrected = [...this.corrected].sort((a, b) => a - b)
    this.corrected.clear()
    return corrected
  }

  /**
   * Reads blocks [first, end) anew beside the kept ones and takes those that differ: their [first, last] pairs, ascending. Null when
   * an edit moved the numbering meanwhile (nothing taken). A block replaced or dropped meanwhile, or named by `isHeld` (typing the
   * file does not have yet), stays as it is.
   */
  async readAgain(first: number, end: number, isHeld: (block: number) => boolean): Promise<number[] | null> {
    const epoch = this.epoch
    const before = new Map<number, PagedBlock | undefined>()
    const reads: Promise<PagedBlock[]>[] = []
    for (let i = first; i < end; i++) before.set(i, this.entries.get(i))
    for (let i = first; i < end; i += this.batchBlocks) reads.push(this.source.renderBlocks(i, Math.min(this.batchBlocks, end - i)))
    const read = (await Promise.all(reads)).flat()
    if (epoch !== this.epoch) return null
    const pairs: number[] = []
    for (const block of read) {
      const old = before.get(block.index)
      if (old === undefined || this.entries.get(block.index) !== old || isHeld(block.index)) continue
      this.settle(block.index)
      if (isSameBlock(old, block)) continue
      this.store(block)
      if (pairs.length > 0 && pairs[pairs.length - 1] === block.index - 1) pairs[pairs.length - 1] = block.index
      else pairs.push(block.index, block.index)
    }
    return pairs
  }

  /**
   * Blocks [first, last] are to be read again (their count unchanged): dropped, fetched anew when next asked. Walks the
   * cache (bounded), never the range. Fetches in flight are kept (the numbering did not change, and pages waiting on them
   * would fail as "not delivered"), but what they bring for [first, last] is not stored: it may be the old HTML (the
   * fetch began before the drop). A page waiting on such a block finds it missing and asks it again (get).
   */
  dropRange(first: number, last: number): void {
    this.generation++
    if (this.pending.size > 0) this.drops.push({ first, last, generation: this.generation })
    for (const [index, block] of this.entries) {
      if (index < first || index > last) continue
      this.entries.delete(index)
      this.settle(index)
      this.characters -= PagedBlockCache.sizeOf(block)
    }
  }

  private take(index: number): void { if (this.doubted.has(index) || this.moved.has(index)) this.taken.add(index) }

  /** Entry `index` is the file's own again, or gone. */
  private settle(index: number): void {
    this.moved.delete(index)
    this.doubted.delete(index)
    this.taken.delete(index)
  }

  /** A block drawn by the host itself (typing not sent yet): measured as it shows. */
  store(block: PagedBlock): void {
    const old = this.entries.get(block.index)
    if (old) { this.characters -= PagedBlockCache.sizeOf(old); this.entries.delete(block.index) }
    this.entries.set(block.index, block)
    this.settle(block.index)
    this.characters += PagedBlockCache.sizeOf(block)
  }

  /** Bumped by every splice: a fetch begun before it brings blocks by the old numbering. */
  private epoch = 0
  /** Bumped by every dropRange: a fetch begun before a drop brings the dropped blocks' old HTML. */
  private generation = 0
  /** The drops made while fetches were in flight (cleared once none is): only those fetches are checked against them. */
  private drops: { first: number; last: number; generation: number }[] = []

  /** A block a fetch begun at `generation` brought that a later dropRange made stale. */
  private droppedSince(index: number, generation: number): boolean {
    for (const drop of this.drops) if (drop.generation > generation && index >= drop.first && index <= drop.last) return true
    return false
  }

  private fetch(first: number, count: number): Promise<void> {
    const epoch = this.epoch
    const generation = this.generation
    const request = this.source.renderBlocks(first, count).then(blocks => {
      if (epoch !== this.epoch) return
      for (const block of blocks) {
        if (this.droppedSince(block.index, generation)) continue
        const old = this.entries.get(block.index)
        if (old) { this.characters -= PagedBlockCache.sizeOf(old); this.entries.delete(block.index) }
        this.entries.set(block.index, block)
        if (old && this.doubted.has(block.index) && !isSameBlock(old, block)) this.corrected.add(block.index)
        this.settle(block.index)
        this.characters += PagedBlockCache.sizeOf(block)
      }
      this.trim(first, first + count)
      if (this.corrected.size > 0) this.onCorrected?.()
    }).finally(() => {
      for (let i = first; i < first + count; i++) if (this.pending.get(i) === request) this.pending.delete(i)
      if (this.pending.size === 0) this.drops = []
    })
    for (let i = first; i < first + count; i++) this.pending.set(i, request)
    return request
  }

  /** Oldest first, down to the capacity; never a pinned block or one just stored ([keepFirst, keepEnd): its caller reads it next). */
  private trim(keepFirst: number, keepEnd: number): void {
    if (this.characters <= this.capacityCharacters) return
    // a bounded number kept so (a view that has every page mounted - a tall host - must not pin the whole cache)
    const kept = new Set<number>()
    for (let index = keepFirst; index < keepEnd; index++) kept.add(index)
    for (const [first, end] of this.pinned()) {
      for (let index = first; index < end && kept.size < MAX_PINNED_BLOCKS; index++) kept.add(index)
      if (kept.size >= MAX_PINNED_BLOCKS) break
    }
    const isPinned = (index: number) => kept.has(index)
    // down to 90 % of the capacity: the next fetches add without a trim (and its pinned set) each
    const target = this.capacityCharacters * 0.9
    for (const [index, block] of this.entries) {
      if (this.characters <= target) break
      if (isPinned(index)) continue
      this.entries.delete(index)
      if (this.taken.has(index)) this.corrected.add(index)       // taken in doubt and never read again: laid out again
      this.settle(index)
      this.characters -= PagedBlockCache.sizeOf(block)
    }
  }
}
