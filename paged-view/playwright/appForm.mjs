// The form in which the app draws a document, for the checks that make their own: the library's stylesheet, read from its source. The other half is the app's tab stops, `placeTabs` (src/tabs.ts), on
// paragraphs with `data-tabs` and plain tab characters. No stand-in for either: what a check makes up can fail where the app is right, and pass where it is wrong.
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const source = fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), '../../FastDocView/Html/WordDocumentHtmlStylesheet.cs'), 'utf8')
const [, rules] = /return \$\$"""\r?\n([\s\S]*?)\r?\n\s*""";/.exec(source)
const FILLS = { Dots: '.', Hyphens: '-', Underscores: '_', MiddleDots: '\\0000B7', Spaces: '\\0000A0' }
const VALUES = [[/^font\./, 'Arial'], [/^sizePt\./, '12'], [/^shaping$/, ''], [/^WordHtmlColor\./, 'dark-text-on-fill']]
/** The library's stylesheet for a document of Arial, 12 pt. */
export const appStylesheet = rules.replace(/\{\{(.+?)\}\}/g, (_, name) => {
  const fill = /^TabLeaders\.(\w+)$/.exec(name)
  if (fill) return FILLS[fill[1]].repeat(400)
  const value = VALUES.find(([pattern]) => pattern.test(name))
  if (!value) throw new Error(`appForm.mjs: the stylesheet has a value it does not know: ${name}`)
  return value[1]
})
