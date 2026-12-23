// Measured with MemoryComparison.java in the tests of the examples, which says how.
const streamed = 24
const normal = 832

export const memory = {
  streamed,
  normal,
  bars: [
    { name: 'Streamed records', megabytes: streamed },
    { name: 'Normal rows in a streamed workbook', megabytes: normal }
  ],
  measuredWith: 'The smallest heap (-Xmx) that worked, with ten short texts in each row, on Java 17.'
}
