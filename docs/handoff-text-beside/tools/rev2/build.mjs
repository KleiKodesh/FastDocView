import { readFileSync, writeFileSync } from 'node:fs'
const s = readFileSync('keptPagesCheck.mjs', 'utf8'), end = "}, `/@fs/", at = s.indexOf('\n', s.indexOf(end)) + 1
writeFileSync('besideRandom.mjs', s.slice(0, at).replace("if (k > 6000)", "if (k > 3000 || view.state().measuredPages > 300)") + readFileSync('tail.txt', 'utf8'))
