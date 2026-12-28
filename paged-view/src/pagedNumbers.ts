import type { PagedSection } from './pagedDocumentSource'
// Page numbers as Word writes them in a format: a section's ST_NumberFormat (decimal, upperRoman, lowerRoman, upperLetter,
// lowerLetter, hebrew1, hebrew2; ECMA-376 17.18.59) or a field's \* switch (Arabic, roman, ROMAN, alphabetic, ALPHABETIC,
// Hebrew1, Hebrew2; 17.16.4.3). The library formats list labels the same way (Html/WordListNumberFormats in FastDocView);
// this is the paged view's copy for page numbers only. Letters repeat (Z, AA, BB) as Word's upperLetter does; hebrew1 is
// the numeric (gematria) form with 15 = ט"ו and 16 = ט"ז written טו / טז, hebrew2 the alphabet in order (from memory of
// Word's output - PAGED-VIEW-DESIGN.md §6).

const ROMAN: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]
const HEBREW_LETTERS = 'אבגדהוזחטיכלמנסעפצקרשת'
const HEBREW_UNITS = ['', 'א', 'ב', 'ג', 'ד', 'ה', 'ו', 'ז', 'ח', 'ט']
const HEBREW_TENS = ['', 'י', 'כ', 'ל', 'מ', 'נ', 'ס', 'ע', 'פ', 'צ']
const HEBREW_HUNDREDS = ['', 'ק', 'ר', 'ש', 'ת']

function roman(n: number): string {
  if (n <= 0 || n >= 4000) return String(n)
  let out = ''
  for (const [value, text] of ROMAN) while (n >= value) { out += text; n -= value }
  return out
}

function letter(n: number): string {
  if (n <= 0) return String(n)
  const index = (n - 1) % 26
  return String.fromCharCode(97 + index).repeat(Math.floor((n - 1) / 26) + 1)
}

function hebrewNumeral(n: number): string {
  if (n <= 0) return String(n)
  let out = ''
  let hundreds = Math.floor((n % 1000) / 100)
  while (hundreds > 4) { out += 'ת'; hundreds -= 4 }
  out += HEBREW_HUNDREDS[hundreds]
  const rest = n % 100
  if (rest === 15) out += 'טו'
  else if (rest === 16) out += 'טז'
  else out += HEBREW_TENS[Math.floor(rest / 10)]! + HEBREW_UNITS[rest % 10]!
  if (n >= 1000) out = hebrewNumeral(Math.floor(n / 1000)) + "'" + out
  return out
}

function hebrewAlphabet(n: number): string {
  if (n <= 0) return String(n)
  const index = (n - 1) % HEBREW_LETTERS.length
  return HEBREW_LETTERS[index]!.repeat(Math.floor((n - 1) / HEBREW_LETTERS.length) + 1)
}

/** Word's chicago note marks: *, †, ‡, §, then each doubled (FastDocView Html/ListNumberingTypes.cs SymbolChicago). */
function chicago(n: number): string {
  if (n <= 0) return String(n)
  return '*†‡§'[(n - 1) % 4]!.repeat(Math.floor((n - 1) / 4) + 1)
}

/** `n` in a section number format (ST_NumberFormat) or a field format switch; decimal when unknown. */
export function formatPageNumber(n: number, format: string | null | undefined): string {
  switch (format ?? '') {
    case 'upperRoman': case 'ROMAN': return roman(n).toUpperCase()
    case 'lowerRoman': case 'roman': return roman(n)
    case 'upperLetter': case 'ALPHABETIC': return letter(n).toUpperCase()
    case 'lowerLetter': case 'alphabetic': return letter(n)
    case 'hebrew1': case 'Hebrew1': case 'HEBREW1': return hebrewNumeral(n)
    case 'hebrew2': case 'Hebrew2': case 'HEBREW2': return hebrewAlphabet(n)
    case 'chicago': return chicago(n)
    default: return String(n)
  }
}

/** True when a section that begins on an odd (even) page falls on number `number`, of the other side: Word prints a blank page first (ECMA-376 17.18.77). */
export const needsBlankForSide = (section: PagedSection, number: number): boolean =>
  section.start === 'OddPage' ? number % 2 === 0 : section.start === 'EvenPage' && number % 2 !== 0

/** The printed number of the page after page `previous`, with `blanks` empty pages between them; `begun`: the section the page begins, which may number its pages anew. */
export function numberAfter(previous: number, blanks: number, begun: PagedSection | null): number {
  const number = begun && begun.pageNumberStart >= 0 ? begun.pageNumberStart : previous + blanks + 1
  return begun && needsBlankForSide(begun, number) ? number + 1 : number
}
