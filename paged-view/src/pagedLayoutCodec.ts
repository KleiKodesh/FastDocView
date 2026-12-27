import type { PageGeometry } from './pagedGeometry'
import type { PagedLayoutSnapshot, PagedRegion } from './pagedLayout'
import { PagedPageList, type PagedPageNote } from './pagedPageList'
import { isTextOffset, type CutCell, type NoteCarry, type PageStart } from './pagedFlow'
import { sameColumns, type TableColumns } from './tableWindow'

/**
 * The page index as a few bytes, for the disk: what the layout needs to show the same pages again and nothing else -
 * page starts (block as a step from the page before, offset, y0), the page's text height only where footnotes shortened it,
 * its notes, and a small table of the distinct page geometries. About 6 bytes a page: a 10,000-page document is ~60 KB,
 * beside the lines index it belongs to. Lengths and positions are LEB128 varints; px values are kept to 1/64 px.
 */
const FORMAT_VERSION = 5   // 5: 4 with the Layout branch's starts: the columns of a table a page goes on with (PageStart.columns), the row it is cut in (CutCell.isCut), a break taken by the block before (PageStart.isBreakTaken). 4: a page that ends before a floating object's line (endsAtNextAt). 3: how far a page's last line reaches below its text height (lastLineGapAt). 2: a start where no text begins is a fraction (pagedFlow placeOffset), and the cells of a cut row
const PIXEL_STEPS = 64
const HAS_REPEATED_HEADER = 1, HAS_CARRY = 2, HAS_OWN_BODY_HEIGHT = 4, HAS_NOTES = 8, HAS_BLANKS_BEFORE = 16, ENDS_PAGE_BEFORE = 32, BREAKS_ANYWHERE = 64, IS_PLACE = 128, HAS_CELLS = 256, HAS_LAST_LINE_GAP = 512, HAS_COLUMNS = 1024, IS_BREAK_TAKEN = 2048, ENDS_AT_NEXT = 4096
/** The steps a place's fraction is written in (pagedFlow placeOffset: a multiple of 2^-27). */
const PLACE_FRACTION_STEPS = 2 ** 27
const NOTE_HAS_FROM = 1, NOTE_HAS_TO = 2

class Writer {
  private bytes = new Uint8Array(1024)
  private length = 0
  private ensure(extra: number) {
    if (this.length + extra <= this.bytes.length) return
    const grown = new Uint8Array(Math.max(this.bytes.length * 2, this.length + extra))
    grown.set(this.bytes)
    this.bytes = grown
  }
  byte(value: number) { this.ensure(1); this.bytes[this.length++] = value }
  varint(value: number) {
    let rest = Math.max(0, Math.round(value))
    while (rest >= 128) { this.byte((rest % 128) | 128); rest = Math.floor(rest / 128) }
    this.byte(rest)
  }
  pixels(value: number) { this.varint(Math.round(value * PIXEL_STEPS)) }
  float(value: number) { this.ensure(8); new DataView(this.bytes.buffer).setFloat64(this.length, value, true); this.length += 8 }
  text(value: string) { const encoded = new TextEncoder().encode(value); this.varint(encoded.length); this.ensure(encoded.length); this.bytes.set(encoded, this.length); this.length += encoded.length }
  result() { return this.bytes.slice(0, this.length) }
}

class Reader {
  private position = 0
  constructor(private readonly bytes: Uint8Array) {}
  byte() { if (this.position >= this.bytes.length) throw new Error('paged layout: truncated'); return this.bytes[this.position++]! }
  varint() { let value = 0, scale = 1; for (;;) { const next = this.byte(); value += (next & 127) * scale; if (next < 128) return value; scale *= 128 } }
  pixels() { return this.varint() / PIXEL_STEPS }
  float() { const value = new DataView(this.bytes.buffer, this.bytes.byteOffset).getFloat64(this.position, true); this.position += 8; return value }
  text() { const length = this.varint(); const value = new TextDecoder().decode(this.bytes.subarray(this.position, this.position + length)); this.position += length; return value }
}

function writeStart(out: Writer, start: PageStart, previousBlock: number, flags: number, previousColumns?: TableColumns) {
  out.varint(start.block - previousBlock)
  out.varint(Math.floor(start.offset))
  if (flags & IS_PLACE) out.varint((start.offset % 1) * PLACE_FRACTION_STEPS)
  out.pixels(start.y0)
  if (flags & HAS_CARRY) {
    out.varint(start.carry!.length)
    for (const carry of start.carry!) { out.varint(carry.block); out.varint(carry.ordinal); out.pixels(carry.shown) }
  }
  if (flags & HAS_BLANKS_BEFORE) out.varint(start.blanksBefore!)
  if (flags & HAS_CELLS) {
    out.varint(start.cells!.length)
    for (const { cell, up, rowHeight, isCut } of start.cells!) { out.varint(cell * 2 + (isCut ? 1 : 0)); out.pixels(up); out.pixels(rowHeight === undefined ? 0 : rowHeight + 1) }
  }
  if (flags & HAS_COLUMNS) {
    // (0: those of the page before)
    const { columns, width } = start.columns!, isSame = sameColumns(previousColumns, start.columns)
    out.varint(isSame ? 0 : columns.length + 1)
    if (!isSame) { for (const one of columns) out.pixels(one); out.pixels(width) }
  }
}

/** The flags a page start itself needs (repeated header, continued notes, empty pages before it, the page before ending at it). */
function startFlags(start: PageStart): number {
  return (start.repeatsHeader ? HAS_REPEATED_HEADER : 0) | (start.carry?.length ? HAS_CARRY : 0) | (start.blanksBefore ? HAS_BLANKS_BEFORE : 0)
    | (start.endsPageBefore ? ENDS_PAGE_BEFORE : 0) | (start.breaksAnywhere ? BREAKS_ANYWHERE : 0) | (isTextOffset(start.offset) ? 0 : IS_PLACE) | (start.cells?.length ? HAS_CELLS : 0) | (start.columns ? HAS_COLUMNS : 0) | (start.isBreakTaken ? IS_BREAK_TAKEN : 0)
}

function readStart(input: Reader, previousBlock: number, flags: number, previousColumns?: TableColumns): PageStart {
  const start: PageStart = { block: previousBlock + input.varint(), offset: input.varint() + (flags & IS_PLACE ? input.varint() / PLACE_FRACTION_STEPS : 0), y0: input.pixels() }
  if (flags & HAS_REPEATED_HEADER) start.repeatsHeader = true
  if (flags & HAS_CARRY) {
    const carry: NoteCarry[] = []
    for (let n = input.varint(); n > 0; n--) carry.push({ block: input.varint(), ordinal: input.varint(), shown: input.pixels() })
    start.carry = carry
  }
  if (flags & ENDS_PAGE_BEFORE) start.endsPageBefore = true
  if (flags & BREAKS_ANYWHERE) start.breaksAnywhere = true
  if (flags & IS_BREAK_TAKEN) start.isBreakTaken = true
  if (flags & HAS_BLANKS_BEFORE) start.blanksBefore = input.varint()
  if (flags & HAS_CELLS) start.cells = Array.from({ length: input.varint() }, () => {
    const named = input.varint(), cut: CutCell = { cell: named >> 1, up: input.pixels() }, held = input.pixels()
    if (named % 2 === 1) cut.isCut = true
    if (held > 0) cut.rowHeight = held - 1
    return cut
  })
  if (flags & HAS_COLUMNS) {
    const count = input.varint()
    if (count === 0 && !previousColumns) throw new Error('paged layout: damaged')
    start.columns = count === 0 ? previousColumns! : { columns: Array.from({ length: count - 1 }, () => input.pixels()), width: input.pixels() }
  }
  return start
}

export function encodePagedLayout(snapshot: PagedLayoutSnapshot): Uint8Array {
  const out = new Writer()
  out.byte(FORMAT_VERSION)
  out.float(snapshot.weightPerPage); out.float(snapshot.measuredWeight); out.varint(snapshot.measuredPages)
  const geometries: PageGeometry[] = []
  const geometryIndex = new Map<string, number>()
  for (const region of snapshot.regions) {
    if (region.kind !== 'run') continue
    const pages = region.run.pages
    for (let i = 0; i < pages.length; i++) {
      const geometry = pages.geometryAt(i)
      if (!geometryIndex.has(geometry.key)) { geometryIndex.set(geometry.key, geometries.length); geometries.push(geometry) }
    }
  }
  out.varint(geometries.length)
  for (const geometry of geometries) {
    out.text(geometry.key)
    for (const value of [geometry.pageWidth, geometry.pageHeight, geometry.bodyLeft, geometry.bodyTop, geometry.bodyWidth, geometry.bodyHeight]) out.float(value)
  }
  out.varint(snapshot.regions.length)
  for (const region of snapshot.regions) {
    if (region.kind === 'gap') { out.byte(0); out.varint(region.gap.first); out.varint(region.gap.end); continue }
    out.byte(1)
    const { pages, next } = region.run
    out.varint(pages.length)
    let previousBlock = 0, previousColumns: TableColumns | undefined
    for (let i = 0; i < pages.length; i++) {
      const geometry = pages.geometryAt(i)
      const start = pages.startAt(i)
      const bodyHeight = pages.bodyHeightAt(i)
      const notes = pages.notesAt(i)
      const flags = startFlags(start)
        | (Math.round(bodyHeight * PIXEL_STEPS) !== Math.round(geometry.bodyHeight * PIXEL_STEPS) ? HAS_OWN_BODY_HEIGHT : 0) | (notes.length ? HAS_NOTES : 0) | (pages.lastLineGapAt(i) > 0 ? HAS_LAST_LINE_GAP : 0) | (pages.endsAtNextAt(i) ? ENDS_AT_NEXT : 0)
      out.varint(geometryIndex.get(geometry.key)!)
      out.varint(flags)
      writeStart(out, start, previousBlock, flags, previousColumns)
      previousBlock = start.block
      previousColumns = start.columns
      if (flags & HAS_OWN_BODY_HEIGHT) out.pixels(bodyHeight)
      if (flags & HAS_LAST_LINE_GAP) out.pixels(pages.lastLineGapAt(i))
      if (flags & HAS_NOTES) {
        out.varint(notes.length)
        for (const note of notes) {
          // a footnote's reference is in a block at or after the page's start (a continued note sits in an earlier block: stored whole then)
          out.varint(note.block)
          out.varint(note.ordinal)
          out.byte((note.from !== undefined ? NOTE_HAS_FROM : 0) | (note.to !== undefined ? NOTE_HAS_TO : 0))
          if (note.from !== undefined) out.pixels(note.from)
          if (note.to !== undefined) out.pixels(note.to)
        }
      }
    }
    out.byte(next ? 1 : 0)
    if (next) { const flags = startFlags(next); out.varint(flags); writeStart(out, next, 0, flags) }
  }
  return out.result()
}

/** Reads what `encodePagedLayout` wrote; throws on a file of another version or a damaged one (the caller then lays out again). */
export function decodePagedLayout(bytes: Uint8Array): PagedLayoutSnapshot {
  const input = new Reader(bytes)
  if (input.byte() !== FORMAT_VERSION) throw new Error('paged layout: another format version')
  const weightPerPage = input.float(), measuredWeight = input.float(), measuredPages = input.varint()
  const geometries: PageGeometry[] = []
  for (let n = input.varint(); n > 0; n--) {
    const key = input.text()
    const pageWidth = input.float(), pageHeight = input.float(), bodyLeft = input.float(), bodyTop = input.float(), bodyWidth = input.float(), bodyHeight = input.float()
    geometries.push({ key, pageWidth, pageHeight, bodyLeft, bodyTop, bodyWidth, bodyHeight })
  }
  const regions: PagedRegion[] = []
  for (let r = input.varint(); r > 0; r--) {
    if (input.byte() === 0) { regions.push({ kind: 'gap', gap: { first: input.varint(), end: input.varint() } }); continue }
    const pages = new PagedPageList()
    let previousBlock = 0, previousColumns: TableColumns | undefined
    for (let n = input.varint(); n > 0; n--) {
      const geometry = geometries[input.varint()]
      if (!geometry) throw new Error('paged layout: damaged')
      const flags = input.varint()
      const start = readStart(input, previousBlock, flags, previousColumns)
      previousBlock = start.block
      previousColumns = start.columns
      const bodyHeight = flags & HAS_OWN_BODY_HEIGHT ? input.pixels() : geometry.bodyHeight
      const lastLineGap = flags & HAS_LAST_LINE_GAP ? input.pixels() : 0
      const notes: PagedPageNote[] = []
      if (flags & HAS_NOTES) {
        for (let k = input.varint(); k > 0; k--) {
          const note: PagedPageNote = { block: input.varint(), ordinal: input.varint() }
          const noteFlags = input.byte()
          if (noteFlags & NOTE_HAS_FROM) note.from = input.pixels()
          if (noteFlags & NOTE_HAS_TO) note.to = input.pixels()
          notes.push(note)
        }
      }
      pages.push(start, geometry, bodyHeight, notes, lastLineGap, (flags & ENDS_AT_NEXT) !== 0)
    }
    let next: PageStart | null = null
    if (input.byte() === 1) { const flags = input.varint(); next = readStart(input, 0, flags) }
    regions.push({ kind: 'run', run: { pages, next } })
  }
  return { regions, weightPerPage, measuredWeight, measuredPages }
}
