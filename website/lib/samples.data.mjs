import fs from 'node:fs'
import { fileURLToPath } from 'node:url'
import { drawnSheet, markedLines, withNewLines } from './samples.mjs'

const file = path => fileURLToPath(new URL(`../../${path}`, import.meta.url))
// The tests of the examples run this code and compare its workbooks with the JSON.
const java = name => file(`examples/src/test/java/com/wesleyhome/poi/examples/website/${name}.java`)
const kotlin = name => file(`examples/src/test/kotlin/com/wesleyhome/poi/examples/website/kotlin/${name}.kt`)
const json = fileURLToPath(new URL('../data/demo.json', import.meta.url))

const REPORTS = ['PlainReport', 'CalculatedReport', 'TotalsReport']
const linesOf = path => markedLines(fs.readFileSync(path, 'utf8'))

export default {
  watch: [...REPORTS.flatMap(name => [java(name), kotlin(name)]), java('StreamedReport'), kotlin('BrokenTable'), json],
  load() {
    const { plain, calculated, totals, brokenTable } = JSON.parse(fs.readFileSync(json, 'utf8'))
    const sheets = [plain, calculated, totals]
    const height = Math.max(...sheets.map(({ rows }) => rows.length))
    return {
      code: {
        kotlin: withNewLines(REPORTS.map(name => linesOf(kotlin(name)))),
        java: withNewLines(REPORTS.map(name => linesOf(java(name))))
      },
      sheets: sheets.map(sheet => ({ name: sheet.sheet, ...drawnSheet(sheet, height) })),
      streamed: linesOf(java('StreamedReport')).join('\n'),
      broken: { code: linesOf(kotlin('BrokenTable')).join('\n'), ...brokenTable }
    }
  }
}
