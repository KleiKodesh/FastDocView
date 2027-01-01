/**
 * The steps the browser lays out in: a 64th of a DEVICE pixel (Chromium LayoutUnit), so of a CSS pixel only where the screen shows one as one. At 125 % it is 1/80 px, and a rectangle tells such a length as the nearest number it
 * has room for (594.7999877929688). Written into a style as it was read, one a hair under its step is cut down to the step below: a table pulled up by that stood a step under the page's top, and a row kept whole went on for ever.
 * (A page under DevTools' or Playwright's `deviceScaleFactor` is only told a scale: it is laid out in 1/64 of a CSS pixel all the same.)
 */

/** The browser's steps in a CSS pixel where `element` is: by the screen's scale and the window's zoom. */
export const stepsPerPixel = (element: Element): number => 64 * (element.ownerDocument.defaultView?.devicePixelRatio || 1)

/** The whole steps in a length read off the screen; what lies between two of them goes down, as in the browser, but not what is a step but for the reading. */
const wholeSteps = (px: number, steps: number) => Math.sign(px) * Math.floor(Math.abs(px) * steps + 0.25)

/** A length read off the screen, in whole steps. */
export const onStep = (px: number, steps: number): number => wholeSteps(px, steps) / steps

/** The same for a style: a quarter of a step more, which the browser cuts off, where the bare number could fall to the step below. */
export const styleOf = (px: number, steps: number): string => `${(wholeSteps(px, steps) + Math.sign(px) / 4) / steps}px`

/** Whether two lengths laid out apart are as good as one: a step between them (one row of a column was read so, its other rows the same). */
export const isSame = (a: number, b: number, steps: number): boolean => Math.abs(a - b) * steps < 1.03
