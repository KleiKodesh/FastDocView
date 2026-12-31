import { NumberedPieces } from './numberedPieces'
import { mergeDirtyRanges, pairsOf, renumberedRanges, type DirtyRange } from './pagedDirtyRanges'
import type { BlockHeight } from './pagedKeptHeights'
import type { PagedBlock, PagedDocumentSource, PagedEditReach } from './pagedDocumentSource'
import type { TableColumns } from './pagedTableRows'
import type { TableShape } from './pagedOwnRows'

/**
 * Whether a block drawn before an edit reads otherwise after it, at `index` now (outside the blocks the edit changed): DocxBlocksChange.Reaches is the
 * rule, this its copy (`beside`: blocks inside its range, named apart by the host). `added`: how many blocks more there are.
 */
export function isReached(block: Pick<PagedBlock, 'list' | 'levels' | 'readsOtherBlocks' | 'showsCounter'> & { notes?: readonly unknown[] }, index: number, added: number, reach: PagedEditReach): boolean {
  const { renumbered, notesFrom, counted, renumbersFrom, beside } = reach
  if (beside) for (let k = 0; k < beside.length; k += 2) if (index >= beside[k]! && index <= beside[k + 1]!) return true
  if (renumbersFrom != null && index >= renumbersFrom) return true
  if (block.readsOtherBlocks && (added !== 0 || reach.isReadElsewhere || renumbered != null || notesFrom != null || counted != null || renumbersFrom != null)) return true
  if (block.showsCounter && counted && index >= counted.first && index < counted.end) return true
  if (notesFrom != null && index >= notesFrom && (block.notes?.length ?? 0) > 0) return true
  if (block.list == null || !renumbered) return false
  return renumbered.some(one => (one.list === null || one.list === block.list) && (one.levels & (block.levels ?? 0)) !== 0 && index >= one.first && index < one.end)
}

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

/** A block held, when it was read last (the oldest go first), and what it takes on a page, once measured (`columns`: of a table whose header rows repeat). */
interface HeldBlock { block: PagedBlock; used: number; height?: BlockHeight; columns?: TableColumns; shape?: TableShape }

/**
 * A block beside `held` changed or went: its height is near what it was, no more exact. One block to either side and no further: the spaces and
 * borders between two paragraphs are theirs alone (pagedFlow.ts buildFlow; LibreOffice flowfrm.cxx SwFlowFrame::CalcUpperSpace reads the frame before,
 * frmtool.cxx SwBorderAttrs::CalcJoinedWithNext the one after). A block an edit further off draws otherwise has another HTML, and is read again.
 */
const neighbourChanged = (held: HeldBlock | undefined): void => { if (held?.height?.isExact) held.height = { ...held.height, isExact: false } }

/** Blocks kept for the pages on screen at most (far more than a screen of pages holds). */
const MAX_PINNED_BLOCKS = 2000

/**
 * A bounded cache of rendered block HTML (least recently used out), filled by windows: a request for a range fetches only the
 * missing blocks, in batches of at most `batchBlocks`, and joins requests already in flight. Never holds the document.
 * Bounded by the HTML it holds (characters, notes included), not by a block count: short blocks no longer crowd out the
 * blocks near the reader during a whole-document layout (the .doc sample, 3773 pages: 75.7 s, 6.0 s waiting for blocks,
 * against 79-81 s and 6.4-6.6 s with 4000 blocks). The blocks `pinned` names (the pages on screen, their footnotes) are never
 * evicted. An edit's splice drops the fetches under way (old numbering); dropRange and dropReached keep them but do not store what
 * they bring for the dropped blocks (old HTML): those are fetched again when asked.
 */
export class PagedBlockCache {
  /** Fetches of one block per get() before it fails as not delivered (a trim or a drop can take it each time). */
  private static readonly refetchAttempts = 3
  /**
   * The blocks held, by their number. A block moved by an edit gets its new `index` when it is read next (peek). Every walk goes over the blocks held
   * (bounded by the capacity), never over the document's numbers.
   */
  private readonly held = new NumberedPieces<HeldBlock>()
  /** The blocks held that walks looked at and the numbers that edits moved, in all: what a test counts. */
  get walked(): number { return this.held.walked }
  private clock = 0
  /** How many of them read other blocks (PagedBlock.readsOtherBlocks). */
  private readers = 0
  private readonly pending = new Map<number, Promise<void>>()
  private characters = 0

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
    const held = this.held.get(index)
    if (!held) return undefined
    held.used = ++this.clock
    if (held.block.index !== index) held.block = { ...held.block, index }
    return held.block
  }

  /** Block `index` is held as `html`: what a pass read before an edit may be another block by now. */
  isHeldAs(index: number, html: string): boolean { return this.held.get(index)?.block.html === html }

  /** What block `index` takes on a page, as last measured with the neighbours it has now. */
  heightOf(index: number): BlockHeight | undefined { return this.held.get(index)?.height }

  /** Block `index` was laid out between its neighbours. An exact height stays when a later flow saw the block only in part. */
  keepHeight(index: number, height: BlockHeight): void {
    const held = this.held.get(index)
    if (held && (height.isExact || !held.height?.isExact || held.height.key !== height.key)) held.height = height
  }

  /** The columns of table `index`, as last measured with `key`: every page it stands on has them (pagedTableRows.ts alignColumns). They go when its text does. */
  columnsOf(index: number, key: string): TableColumns | undefined {
    const columns = this.held.get(index)?.columns
    return columns?.key === key ? columns : undefined
  }
  /** What the pages of long table `index` lay out only their own rows by, as last measured with `key`. */
  shapeOf(index: number, key: string): TableShape | undefined {
    const shape = this.held.get(index)?.shape
    return shape?.key === key ? shape : undefined
  }
  keepShape(index: number, shape: TableShape): void {
    const held = this.held.get(index)
    if (!held) return
    held.shape = shape
    if (!shape.isFixed) held.columns = shape                      // (alignColumns: such a table's rows have them by themselves)
  }
  keepColumns(index: number, columns: TableColumns): void {
    const held = this.held.get(index)
    if (held) held.columns = columns
  }

  /** The blocks held now, by their number (their ages stay): what a test reads. */
  heldBlocks(): Map<number, PagedBlock> { return new Map([...this.held].map(([index, { block }]) => [index, block])) }

  private isHeld(index: number): boolean { return this.held.get(index) !== undefined }

  /** Block `block.index` held as it is now, in place of what was held for it. */
  private hold(block: PagedBlock): void {
    const now: HeldBlock = { block, used: ++this.clock }, old = this.held.set(block.index, now)
    if (old) {
      this.uncount(old.block)
      now.height = old.height
      if (old.block.html !== block.html) neighbourChanged(now)
      else now.columns = old.columns
    }
    if (old?.block.html !== block.html) this.neighboursChanged(block.index, block.index)
    this.characters += PagedBlockCache.sizeOf(block)
    if (block.readsOtherBlocks) this.readers++
  }

  /** Blocks [first, last] changed, came or went. */
  private neighboursChanged(first: number, last: number): void {
    neighbourChanged(this.held.get(first - 1))
    neighbourChanged(this.held.get(last + 1))
  }

  /** A block held no more: its size and its reading of others taken off. */
  private uncount(block: PagedBlock): void {
    this.characters -= PagedBlockCache.sizeOf(block)
    if (block.readsOtherBlocks) this.readers--
  }

  /** The blocks held that `goes` names go, in one walk over those held. Returns their numbers, ascending. */
  private takeOut(goes: (held: HeldBlock, index: number) => boolean): number[] {
    const gone = this.held.takeOut(goes)
    for (let i = 0, from = 0; i < gone.length; i++) {
      this.uncount(gone[i]![1].block)
      if (gone[i + 1]?.[0] === gone[i]![0] + 1) continue
      this.neighboursChanged(gone[from]![0], gone[i]![0])
      from = i + 1
    }
    return gone.map(([index]) => index)
  }

  /** Whether an edit can reach a block held outside those it changed: nothing named and no block held that reads others - none is looked at. */
  private mayReach({ renumbered, notesFrom, counted, renumbersFrom, beside }: PagedEditReach): boolean {
    return this.readers > 0 || renumbered != null || notesFrom != null || counted != null || renumbersFrom != null || beside != null
  }

  /** True when every block of [first, first + count) is cached. */
  has(first: number, count: number): boolean {
    for (let i = first; i < first + count; i++) if (!this.isHeld(i)) return false
    return true
  }

  /** Blocks [first, first + count) (clamped to the known blocks), fetched where missing. */
  async get(first: number, count: number): Promise<PagedBlock[]> {
    const end = Math.min(first + count, this.source.knownBlockCount())
    const waits: Promise<void>[] = []
    let missingStart = -1
    for (let i = first; i <= end; i++) {
      const isMissing = i < end && !this.isHeld(i) && !this.pending.has(i)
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
      let block = this.peek(i)
      // not here: fetched for another request and trimmed again before this one read it (the cache is full while a whole
      // document is laid out), or brought by a fetch begun before a dropRange of it (not stored, old HTML) - asked again, as
      // this request's own, a few times (a drop can land during the new fetch too)
      for (let attempt = 0; !block && attempt < PagedBlockCache.refetchAttempts; attempt++) {
        if (this.pending.has(i)) await this.pending.get(i)
        else await this.fetch(i, Math.min(this.batchBlocks, end - i))
        block = this.peek(i)
      }
      if (!block) throw new BlockNotDeliveredError(i)       // never measure a block as empty
      result.push(block)
    }
    return result
  }

  /**
   * An edit replaced blocks [first, oldLast] by [first, newLast]: those go (read again when asked), and the blocks elsewhere it reaches (isReached: a list
   * number after it, say). Every other block is kept, the ones after the edit under their new number - VS Code keeps the lines after an added one and moves
   * only their number (viewLayer.ts RenderedLinesCollection.onLinesInserted / onLinesDeleted). Nothing is made again for a block that only moves. Fetches under
   * way bring the old numbering: they are dropped (asked again when needed). Returns the reached blocks that went, ascending, by their new number.
   */
  splice(first: number, oldLast: number, newLast: number, reach: PagedEditReach): number[] {
    this.epoch++
    this.pending.clear()
    this.drops = []
    const added = newLast - oldLast
    for (const { block } of this.held.replace(first, oldLast, newLast)) this.uncount(block)
    this.neighboursChanged(first, newLast)
    this.provisional = renumberedRanges(this.provisional, { first, oldLast, newLast })
    return this.mayReach(reach) ? this.takeOut(({ block }, index) => isReached(block, index, added, reach)) : []
  }

  /**
   * An edit that kept the count reaches blocks outside those it changed: they go (as in dropRange, a fetch under way does not bring them back). Returns
   * them, ascending.
   */
  dropReached(reach: PagedEditReach): number[] {
    if (!this.mayReach(reach) && this.pending.size === 0) return []
    return this.drop((block, index) => isReached(block, index, 0, reach))
  }

  /**
   * Blocks [first, last] are to be read again (their count unchanged): dropped, fetched anew when next asked. Walks the
   * cache (bounded), never the range. Fetches in flight are kept (the numbering did not change, and pages waiting on them
   * would fail as "not delivered"), but what they bring for [first, last] is not stored: it may be the old HTML (the
   * fetch began before the drop). A page waiting on such a block finds it missing and asks it again (get).
   */
  dropRange(first: number, last: number): void {
    this.drop((_, index) => index >= first && index <= last)
  }

  /** The blocks `isStale` names go, and a fetch under way does not store them. Returns their numbers. */
  private drop(isStale: (block: PagedBlock, index: number) => boolean): number[] {
    this.generation++
    if (this.pending.size > 0) this.drops.push({ isStale, generation: this.generation })
    return this.takeOut(({ block }, index) => isStale(block, index))
  }

  /** A block drawn by the host itself (typing not sent yet): measured as it shows. */
  store(block: PagedBlock): void { this.hold(block) }

  /** Bumped by every splice: a fetch begun before it brings blocks by the old numbering. */
  private epoch = 0
  /** Provisional blocks read (PagedBlock.provisional), held or let go since: they were laid out as they were. */
  private provisional: DirtyRange[] = []

  /** The provisional blocks read so far, asked for once the index is complete: they read otherwise now. */
  takeProvisional(): DirtyRange[] {
    const taken = this.provisional
    this.provisional = []
    return taken
  }

  /** Bumped by every drop: a fetch begun before a drop brings the dropped blocks' old HTML. */
  private generation = 0
  /** The drops made while fetches were in flight (cleared once none is): only those fetches are checked against them. */
  private drops: { isStale: (block: PagedBlock, index: number) => boolean; generation: number }[] = []

  /** A block a fetch begun at `generation` brought that a later drop made stale. */
  private droppedSince(block: PagedBlock, generation: number): boolean {
    return this.drops.some(drop => drop.generation > generation && drop.isStale(block, block.index))
  }

  private fetch(first: number, count: number): Promise<void> {
    const epoch = this.epoch
    const generation = this.generation
    const request = this.source.renderBlocks(first, count).then(blocks => {
      if (epoch !== this.epoch) return
      for (const block of blocks) {
        if (!this.droppedSince(block, generation)) this.hold(block)
      }
      const provisional = blocks.filter(block => block.provisional)
      if (provisional.length > 0) this.provisional = mergeDirtyRanges(this.provisional, pairsOf(provisional.map(block => block.index)))
      this.trim(first, first + count)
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
    // down to 90 % of the capacity: the next fetches add without a trim (and its pinned set) each
    const target = this.capacityCharacters * 0.9
    const oldest = [...this.held].filter(([index]) => !kept.has(index)).map(([, held]) => held).sort((a, b) => a.used - b.used)
    let characters = this.characters
    const gone = new Set<HeldBlock>()
    for (const held of oldest) {
      if (characters <= target) break
      characters -= PagedBlockCache.sizeOf(held.block)
      gone.add(held)
    }
    this.takeOut(held => gone.has(held))
  }
}
