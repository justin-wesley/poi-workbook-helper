import assert from 'node:assert/strict'
import { test } from 'node:test'
import samples from '../lib/samples.data.mjs'
import { sourceUrl } from '../lib/project.mjs'
import { drawnSheet, markedLines, withNewLines } from '../lib/samples.mjs'

const added = (language, step) => samples.load().code[language][step].filter(({ isNew }) => isNew).map(({ text }) => text.trim())

test('takes the marked parts of a source without their indentation', () => {
  const source = 'class A {\r\n    // website:start\r\n    a(\r\n        b)\r\n    // website:end\r\n        // website:start\r\n        c\r\n        // website:end\r\n}'
  assert.deepEqual(markedLines(source), ['a(', '    b)', '', 'c'])
})

test('refuses a source without markers', () => assert.throws(() => markedLines('class A {}'), /website:start/))

test('marks what a step adds, but not a comma that it needs', () => {
  const [first, second] = withNewLines([['a(', '  b', ')'], ['a(', '  b,', '  c', ')']])
  assert.ok(first.every(({ isNew }) => !isNew))
  assert.deepEqual(second.filter(({ isNew }) => isNew).map(({ text }) => text), ['  c'])
})

for (const language of ['kotlin', 'java']) {
  test(`the ${language} code marks the annotation and then the totals`, () => {
    assert.deepEqual(added(language, 0), [])
    assert.deepEqual(added(language, 1), [
      '@CalculatedColumn(', 'header = "Total", formula = "[@Quantity]*[@Price]",', 'columnType = ColumnType.CURRENCY', ')'
    ])
    assert.deepEqual(added(language, 2), ['totalFunction = TotalsRowFunction.SUM'])
  })
}

test('the code is without imports and markers', () => {
  const { code, streamed, broken } = samples.load()
  const all = JSON.stringify([code, streamed, broken])
  assert.doesNotMatch(all, /import |website:|DemoOrders/)
  assert.equal(code.java[0][0].text, '@Report(title = "January orders")')
})

const LOOK = { style: 'TableStyleMedium6', fontSizes: { title: 28, cells: 11 } }

test('draws only table styles whose colors are known', () => {
  const sheet = { ...LOOK, table: 'A1:A2', totals: false, merged: [], rows: [['A'], ['1']] }
  assert.deepEqual(drawnSheet(sheet, 2).look, { '--style': '#a02b93', '--band': '#f2ceef', '--title-size': '2.545em' })
  assert.throws(() => drawnSheet({ ...sheet, style: 'TableStyleMedium2' }, 2), /which colors TableStyleMedium2 has/)
})

test('links to the files with the imports, of the tag in a release', () => {
  const { sources } = samples.load()
  assert.match(sources.java[2], /\/blob\/(main|v[\d.]+)\/examples\/src\/test\/java\/.+\/TotalsReport\.java$/)
  assert.match(sources.brokenTable, /\/kotlin\/BrokenTable\.kt$/)
  assert.match(sourceUrl('a/B.java', '1.0.0'), /\/blob\/v1\.0\.0\/a\/B\.java$/)
  assert.match(sourceUrl('a/B.java', '1.0.1-SNAPSHOT'), /\/blob\/main\/a\/B\.java$/)
})

test('draws the title, the headers, the stripes and the totals', () => {
  const sheet = drawnSheet({
    ...LOOK, table: 'A2:B5', totals: true, merged: ['A1:B1'],
    rows: [['Orders', ''], ['Item', 'Price'], ['A', '$1'], ['B', '$2'], ['Total', '$3']]
  }, 6)
  const classes = sheet.rows.map(({ cells }) => ['title', 'head', 'band', 'sum'].filter(name => cells[0][name]).join())
  assert.deepEqual(sheet.letters, ['A', 'B'])
  assert.deepEqual(classes, ['title', 'head', 'band', '', 'sum', ''])
  assert.deepEqual(sheet.rows[0].cells.map(({ text, span }) => [text, span]), [['Orders', 2]])
  assert.deepEqual(sheet.rows[4].cells.map(({ number }) => number), [false, true])
})

test('all sheets have the same height, so that the page does not jump', () => {
  assert.deepEqual(samples.load().sheets.map(({ rows }) => rows.length), [7, 7, 7])
})
