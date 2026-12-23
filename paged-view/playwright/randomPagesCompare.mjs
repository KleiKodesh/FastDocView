/**
 * Prints the documents that are not right in this tree (`here`) beside the base's results. First of all the ones that are not on the known list
 * (`isKnown`): they were right here before, whatever the base makes of them.
 */
export function compare(here, base, isKnown) {
  const groups = { 'WRONG HERE AND NOT KNOWN: right here before, also where the base is wrong': [], 'NEW HERE, right on the base': [], 'wrong on both, the same first problem': [], 'wrong on both, other problems': [], 'timed out on one of them, not comparable': [] }
  const [isLost, isNew, isSame, isOther, isOpen] = Object.values(groups)
  for (const [kind, documents] of Object.entries(here)) for (const [name, { state, first }] of Object.entries(documents)) {
    if (state === 'right') continue
    const there = base[kind]?.[name]
    const group = !there || there.state === 'timed out' || (state === 'timed out' && there.state !== 'right') ? isOpen : there.state === 'right' ? isNew : there.first === first ? isSame : isOther
    const line = `${kind} ${name}: ${state} here (${first.slice(0, 160)})${group === isNew || group === isSame ? '' : `; base ${there?.state ?? 'not run'} (${there?.first.slice(0, 160) ?? ''})`}`
    group.push(line)
    if (state === 'wrong' && !isKnown(kind, name)) isLost.push(line)
  }
  for (const [title, lines] of Object.entries(groups)) console.log(`${title}: ${lines.length}${lines.map(line => `\n  ${line}`).join('')}`)
}
