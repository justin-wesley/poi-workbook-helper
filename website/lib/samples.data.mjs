import fs from 'node:fs'
import { file, projectVersion, properties, sourceUrl } from './project.mjs'
import { drawnSheet, markedLines, withNewLines } from './samples.mjs'

// The tests of the examples run this code and compare its workbooks with the JSON.
const java = name => `examples/src/test/java/com/wesleyhome/poi/examples/website/${name}.java`
const kotlin = name => `examples/src/test/kotlin/com/wesleyhome/poi/examples/website/kotlin/${name}.kt`
const json = file('website/data/demo.json')

const REPORTS = ['PlainReport', 'CalculatedReport', 'TotalsReport']
const linesOf = path => markedLines(fs.readFileSync(file(path), 'utf8'))

export default {
  watch: [...[...REPORTS.flatMap(name => [java(name), kotlin(name)]), java('StreamedReport'), kotlin('BrokenTable')].map(file), json, properties],
  load() {
    const { plain, calculated, totals, brokenTable } = JSON.parse(fs.readFileSync(json, 'utf8'))
    const sheets = [plain, calculated, totals]
    const height = Math.max(...sheets.map(({ rows }) => rows.length))
    const urlOf = path => sourceUrl(path, projectVersion())
    return {
      sources: {
        kotlin: REPORTS.map(name => urlOf(kotlin(name))),
        java: REPORTS.map(name => urlOf(java(name))),
        streamed: urlOf(java('StreamedReport')),
        brokenTable: urlOf(kotlin('BrokenTable'))
      },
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
