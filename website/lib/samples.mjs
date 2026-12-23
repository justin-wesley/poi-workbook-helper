const MARKED = /^ *\/\/ website:start\n(.*?)^ *\/\/ website:end$/gms

/** The lines between the website markers, without the indentation of each part. */
export function markedLines(source) {
  const parts = [...source.replace(/\r\n/g, '\n').matchAll(MARKED)].map(([, part]) => {
    const lines = part.trimEnd().split('\n')
    const indent = Math.min(...lines.filter(line => line !== '').map(line => line.match(/^ */)[0].length))
    return lines.map(line => line.slice(indent))
  })
  if (parts.length === 0) throw new Error('The source has no "// website:start" and "// website:end"')
  return parts.flatMap((lines, index) => (index === 0 ? lines : ['', ...lines]))
}

const withoutComma = line => line.replace(/,$/, '')

/** The lines of each step, with those marked that the step before does not have. */
export function withNewLines(steps) {
  return steps.map((lines, step) => {
    const before = steps[step - 1]?.map(withoutComma)
    // A closing parenthesis can also be new, although there is another one.
    const added = before ? lines.length - before.length : 0
    const from = before ? lines.findIndex((line, index) => withoutComma(line) !== before[index]) : 0
    return lines.map((text, index) => ({ text, isNew: index >= from && index < from + added }))
  })
}

/** The colors that Excel shows for the table styles that data/demo.json has, in its current default theme. */
const STYLE_COLORS = {
  TableStyleMedium6: { '--style': '#a02b93', '--band': '#f2ceef' }
}

const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'

function area(reference) {
  const [, left, top, right, bottom] = reference.match(/^([A-Z])(\d+):([A-Z])(\d+)$/)
  return { left: LETTERS.indexOf(left), top: Number(top), right: LETTERS.indexOf(right), bottom: Number(bottom) }
}

/** The rows of a sheet in data/demo.json as the page draws them, filled up with empty ones to `height`. */
export function drawnSheet({ table, style, fontSizes, totals, merged, rows }, height) {
  const colors = STYLE_COLORS[style]
  if (!colors) throw new Error(`Look up in Excel which colors ${style} has, and add them to STYLE_COLORS`)
  const width = rows[0].length
  const { top, bottom } = area(table)
  const merges = merged.map(area)
  const filled = [...rows, ...Array.from({ length: height - rows.length }, () => Array(width).fill(''))]
  return {
    look: { ...colors, '--title-size': `${(fontSizes.title / fontSizes.cells).toFixed(3)}em` },
    letters: [...LETTERS.slice(0, width)],
    rows: filled.map((texts, index) => {
      const number = index + 1
      const isTotals = totals && number === bottom
      const isData = number > top && number <= bottom && !isTotals
      const cells = texts.flatMap((text, column) => {
        const merge = merges.find(it => it.top === number && column >= it.left && column <= it.right)
        if (merge && column > merge.left) return []
        return {
          text,
          span: merge ? merge.right - merge.left + 1 : 1,
          title: merge !== undefined,
          head: number === top,
          band: isData && (number - top) % 2 === 1,
          sum: isTotals,
          number: /^[$\d]/.test(text)
        }
      })
      return { number, cells }
    })
  }
}
