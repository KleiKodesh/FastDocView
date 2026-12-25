/** Blocks a piece holds when made; one an edit made longer than twice that is cut again. */
const PIECE = 256

/**
 * The weights of the blocks (an estimate: text length), summed up to any block, and changed where an edit changed the blocks. As VS Code's prefix sums
 * (prefixSumComputer.ts PrefixSumComputer: the values, the sums, and the index up to which they hold - `prefixSumValidIndex`), but over pieces of
 * a few hundred blocks: there an inserted line has the values after it copied and summed again when asked; here only the edit's piece is written, and the sums of
 * the pieces after it (one of 256 blocks) are added up again when asked.
 */
export class PagedWeights {
  private pieces: Int32Array[] = []
  /** Blocks and weight up to the end of each piece; those of the pieces before `valid` hold. */
  private ends: number[] = []
  private sums: number[] = []
  private valid = 0
  /** The weights read or written, in all: what a test counts. */
  touched = 0

  constructor(weights: Int32Array = new Int32Array(0)) {
    this.pieces = PagedWeights.cut(weights)
    this.touched += weights.length
  }

  private static cut(weights: Int32Array): Int32Array[] {
    const pieces: Int32Array[] = []
    for (let at = 0; at < weights.length; at += PIECE) pieces.push(weights.slice(at, at + PIECE))
    return pieces
  }

  get length(): number { this.sumUp(); return this.ends[this.pieces.length - 1] ?? 0 }
  get total(): number { this.sumUp(); return this.sums[this.pieces.length - 1] ?? 0 }

  private sumUp(): void {
    for (; this.valid < this.pieces.length; this.valid++) {
      const piece = this.pieces[this.valid]!
      this.ends[this.valid] = (this.ends[this.valid - 1] ?? 0) + piece.length
      this.sums[this.valid] = (this.sums[this.valid - 1] ?? 0) + this.sumOf(piece)
    }
  }

  /** Each piece's own sum: a piece is never written again, an edit puts another in its place. */
  private readonly pieceSums = new WeakMap<Int32Array, number>()
  private sumOf(piece: Int32Array): number {
    let sum = this.pieceSums.get(piece)
    if (sum === undefined) {
      sum = 0
      for (let i = 0; i < piece.length; i++) sum += piece[i]!
      this.touched += piece.length
      this.pieceSums.set(piece, sum)
    }
    return sum
  }

  /** The piece that holds block `block` (the last one for a block past them), by a binary search. */
  private pieceAt(block: number): number {
    this.sumUp()
    let low = 0, high = Math.max(0, this.pieces.length - 1)
    while (low < high) {
      const middle = (low + high) >> 1
      if (this.ends[middle]! <= block) low = middle + 1
      else high = middle
    }
    return low
  }

  /** The weight of the blocks before `end`, all of them when there are fewer. */
  before(end: number): number {
    if (end >= this.length) return this.total
    if (end <= 0) return 0
    const at = this.pieceAt(end), piece = this.pieces[at]!, from = this.ends[at - 1] ?? 0, inside = end - from
    let sum = this.sums[at - 1] ?? 0
    for (let i = 0; i < inside; i++) sum += piece[i]!
    this.touched += inside
    return sum
  }

  /**
   * An edit replaced blocks [first, oldLast] by [first, newLast]: each of the new ones weighs as the first of the old did, until it is weighed (weigh). `end`: how
   * many blocks have a weight here after the edit at most - those past them (the endnotes) come and go without one.
   */
  splice(first: number, oldLast: number, newLast: number, end = Infinity): void {
    const length = this.length
    if (first >= length) return
    newLast = Math.min(newLast, end - 1)
    const from = this.pieceAt(first), to = this.pieceAt(Math.min(oldLast, length - 1))
    const head = this.pieces[from]!, headEnd = first - (this.ends[from - 1] ?? 0)
    const tail = this.pieces[to]!, tailStart = Math.min(tail.length, Math.max(0, oldLast + 1 - (this.ends[to - 1] ?? 0)))
    const added = newLast - first + 1, written = new Int32Array(headEnd + added + tail.length - tailStart)
    written.set(head.subarray(0, headEnd))
    written.fill(head[headEnd]!, headEnd, headEnd + added)
    written.set(tail.subarray(tailStart), headEnd + added)
    this.touched += written.length
    const pieces = written.length > 2 * PIECE ? PagedWeights.cut(written) : written.length > 0 ? [written] : []
    if (pieces.length <= 1000) this.pieces.splice(from, to - from + 1, ...pieces)
    else this.pieces = this.pieces.slice(0, from).concat(pieces, this.pieces.slice(to + 1))      // (a big paste: more than a call takes as arguments)
    this.valid = Math.min(this.valid, from)
  }

  /** The blocks from `first` on weigh `weights` (those past the last one held are passed over). */
  weigh(first: number, weights: readonly number[]): void {
    const end = Math.min(first + weights.length, this.length)
    for (let block = first; block < end;) {
      const at = this.pieceAt(block), from = this.ends[at - 1] ?? 0, piece = this.pieces[at]!.slice(), pieceEnd = Math.min(end, from + piece.length)
      for (; block < pieceEnd; block++) piece[block - from] = weights[block - first]!
      this.touched += piece.length
      this.pieces[at] = piece
      this.valid = at
    }
  }
}
