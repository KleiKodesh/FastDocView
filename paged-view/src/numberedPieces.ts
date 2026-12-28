/** Items a piece holds when made; one that grew longer than twice that is cut again. */
const PIECE = 256

/** Some of the items, ascending; the number of `items[i]` is `numbers[i] + shift`. */
interface Piece<T> { shift: number; numbers: number[]; items: T[] }

/**
 * Items under ascending numbers with gaps (the blocks held), in pieces of a few hundred: an edit writes the numbers of its own piece and one shift for each
 * piece after it. VS Code's view layer keeps its lines in one array and writes each number after an added line (viewLayer.ts
 * RenderedLinesCollection.onLinesInserted), but it holds the lines on screen only; the blocks held here can be tens of thousands.
 */
export class NumberedPieces<T> {
  /** None is empty. */
  private pieces: Piece<T>[] = []
  /** Numbers and shifts written by edits and items looked at by whole walks, in all: what a test counts. */
  walked = 0

  /** The last piece that starts at `number` or before it, else the first one. */
  private pieceAt(number: number): number {
    let low = 0, high = Math.max(0, this.pieces.length - 1)
    while (low < high) {
      const middle = (low + high + 1) >> 1, piece = this.pieces[middle]!
      if (piece.numbers[0]! + piece.shift <= number) low = middle
      else high = middle - 1
    }
    return low
  }

  /** The place in `piece` of `number`, or of the first one after it. */
  private static placeIn({ numbers, shift }: Piece<unknown>, number: number): number {
    let low = 0, high = numbers.length
    while (low < high) {
      const middle = (low + high) >> 1
      if (numbers[middle]! + shift < number) low = middle + 1
      else high = middle
    }
    return low
  }

  get(number: number): T | undefined {
    const piece = this.pieces[this.pieceAt(number)]
    if (!piece) return undefined
    const at = NumberedPieces.placeIn(piece, number)
    return at < piece.numbers.length && piece.numbers[at]! + piece.shift === number ? piece.items[at] : undefined
  }

  /** `item` under `number`, in place of the one there, which is returned. */
  set(number: number, item: T): T | undefined {
    const which = this.pieceAt(number), piece = this.pieces[which]
    if (!piece) { this.pieces.push({ shift: 0, numbers: [number], items: [item] }); return undefined }
    const at = NumberedPieces.placeIn(piece, number)
    if (at < piece.numbers.length && piece.numbers[at]! + piece.shift === number) {
      const old = piece.items[at]
      piece.items[at] = item
      return old
    }
    piece.numbers.splice(at, 0, number - piece.shift)
    piece.items.splice(at, 0, item)
    if (piece.items.length > 2 * PIECE) this.pieces.splice(which + 1, 0, { shift: piece.shift, numbers: piece.numbers.splice(PIECE), items: piece.items.splice(PIECE) })
    return undefined
  }

  /** The items numbered [first, oldLast] go, and those after them move by newLast - oldLast. Returns the ones that went. */
  replace(first: number, oldLast: number, newLast: number): T[] {
    const added = newLast - oldLast, gone: T[] = [], from = this.pieceAt(first)
    let emptyFrom = -1, empty = 0
    for (let which = from; which < this.pieces.length; which++) {
      const piece = this.pieces[which]!, at = NumberedPieces.placeIn(piece, first), end = NumberedPieces.placeIn(piece, oldLast + 1)
      if (end > at) {
        gone.push(...piece.items.splice(at, end - at))
        piece.numbers.splice(at, end - at)
        if (piece.items.length === 0) { if (empty++ === 0) emptyFrom = which; continue }
      }
      if (added === 0) { if (end < piece.items.length) break; continue }
      if (at === 0) { piece.shift += added; this.walked++; continue }
      for (let i = at; i < piece.numbers.length; i++) piece.numbers[i]! += added
      this.walked += piece.numbers.length - at
    }
    if (empty > 0) this.pieces.splice(emptyFrom, empty)
    return gone
  }

  /** Each item with its number, ascending. */
  * [Symbol.iterator](): Generator<[number, T]> {
    for (const { shift, numbers, items } of this.pieces) for (let i = 0; i < items.length; i++) yield [numbers[i]! + shift, items[i]!]
  }

  /** The items `goes` names go. Returns them with their numbers, ascending. */
  takeOut(goes: (item: T, number: number) => boolean): [number, T][] {
    const gone: [number, T][] = [], pieces: Piece<T>[] = []
    let last: Piece<T> | undefined
    for (const one of this) {
      this.walked++
      if (goes(one[1], one[0])) { gone.push(one); continue }
      if (!last || last.items.length === PIECE) pieces.push(last = { shift: 0, numbers: [], items: [] })
      last.numbers.push(one[0])
      last.items.push(one[1])
    }
    if (gone.length > 0) this.pieces = pieces
    return gone
  }
}
