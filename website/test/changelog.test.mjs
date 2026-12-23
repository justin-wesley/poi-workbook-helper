import assert from 'node:assert/strict'
import { test } from 'node:test'
import { parseChangelog, shownRelease } from '../lib/changelog.mjs'

const changelog = (...versions) => `# Changelog

Intro.

## [Unreleased]

${versions.join('\n\n')}

## Earlier versions

See the tags.

[Unreleased]: https://example.com/compare/v2.0.0...HEAD
[2.0.0]: https://example.com/compare/v1.0.0...v2.0.0
`

const only = body => parseChangelog(changelog(`## [2.0.0] - 2026-01-02\n\n${body}`)).versions[0]
const fixed = entries => only(`### Fixed\n\n${entries}`)

test('reads each version and leaves out [Unreleased]', () => {
  const text = changelog('## [2.0.0] - 2026-01-02\n\n### Fixed\n\n- Two', '## [1.0.0] - 2025-01-02\n\n### Added\n\n- One')
  const { versions, earlier } = parseChangelog(text.replace('## [Unreleased]\n', '## [Unreleased]\n\n### Fixed\n\n- Secret\n'))

  assert.deepEqual(versions.map(({ version, date }) => [version, date]), [['2.0.0', '2026-01-02'], ['1.0.0', '2025-01-02']])
  assert.equal(versions[0].link, 'https://example.com/compare/v1.0.0...v2.0.0')
  assert.equal(versions[1].link, null)
  assert.equal(versions[0].sections[0].title, 'Fixed')
  assert.match(earlier, /See the tags/)
  assert.doesNotMatch(JSON.stringify(versions) + earlier, /Secret|example\.com\/compare\/v2/)
})

test('reads a file with Windows line endings', () => {
  const { versions } = parseChangelog(changelog('## [2.0.0] - 2026-01-02\n\n### Fixed\n\n- **One.** Two').replace(/\n/g, '\r\n'))
  assert.deepEqual(versions[0].news, [{ title: 'One', text: '' }])
})

test('keeps the text before the first section, and headings inside one', () => {
  const { intro, sections } = only('The *first* release.\n\n### Added\n\n#### Tables\n\n- One')
  assert.equal(intro, '<p>The <em>first</em> release.</p>\n')
  assert.match(sections[0].html, /<h4>Tables<\/h4>/)
})

test('escapes text that looks like a tag, inside and outside code', () => {
  const { html } = fixed('- A `List<T>`, a <T> and a <script>alert(1)</script> with {{ braces }}').sections[0]
  assert.match(html, /<code>List&lt;T&gt;<\/code>, a &lt;T&gt; and a &lt;script&gt;/)
  assert.match(html, /\{\{ braces \}\}/)
})

test('links issue numbers, but not in code, links or other words', () => {
  const { html } = fixed('- (#12), #13. `#14` [see #15](https://example.com) a#16 Fixtures #ranges').sections[0]
  assert.deepEqual([...html.matchAll(/issues\/(\d+)/g)].map(([, number]) => number), ['12', '13'])
})

test('links addresses, but not file names', () => {
  const { html } = fixed('- https://example.com/a and README.md and java.io').sections[0]
  assert.deepEqual([...html.matchAll(/href="([^"]+)"/g)].map(([, href]) => href), ['https://example.com/a'])
})

test('leaves the link definitions out of the last section', () => {
  const text = '## [Unreleased]\n\n### Highlights\n\n- **A.** b\n\n[Unreleased]: https://example.com/commits/main\n[x]: https://example.com/x "Title"\n'
  assert.deepEqual(parseChangelog(text), { versions: [], news: [{ title: 'A', text: 'b' }], earlier: '' })
  const released = text.replace('## [Unreleased]\n', '## [Unreleased]\n\n## [1.0.0] - 2026-01-02\n')
  assert.doesNotMatch(parseChangelog(released).versions[0].sections[0].html, /example/)
})

test('uses the Highlights as news', () => {
  const { news, sections } = only('### Highlights\n\n- **Use `a`.** Not b (#3).\n- **Two**\n\n### Fixed\n\n- **Three.** Four')
  assert.equal(news[0].title, 'Use <code>a</code>')
  assert.match(news[0].text, /^Not b \(<a href="[^"]+\/issues\/3"/)
  assert.deepEqual(news[1], { title: 'Two', text: '' })
  assert.equal(news.length, 2)
  assert.deepEqual(sections.map(({ title }) => title), ['Highlights', 'Fixed'])
})

test('without Highlights, uses the bold titles of the first four top-level entries', () => {
  const { news } = only(
    '### Upgrade notes\n\n- **A.** x\n  - **Nested.** y\n\n### Fixed\n\n- plain\n- **B** (#1). x\n- **C.** x\n- **D.** x\n- **E.** x'
  )
  assert.deepEqual(news.map(({ title }) => title), ['A', 'B', 'C', 'D'])
  assert.ok(news.every(({ text }) => text === ''))
})

test('without bold titles, uses the first four entries', () => {
  const { news } = only('### Added\n\n- One `a`\n\n### Fixed\n\n- Two\n- Three\n- Four\n- Five')
  assert.deepEqual(news.map(({ title }) => title), [null, null, null, null])
  assert.deepEqual(news.map(({ text }) => text), ['One <code>a</code>', 'Two', 'Three', 'Four'])
})

for (const [name, entry, message] of [
  ['a relative link', 'More in [the start page](docs/api-site.md).',
    /the entry "More in the start page\." links to docs\/api-site\.md\. Write the whole address, such as https:\/\/github\.com\/wesleyhome-com\/poi-workbook-helper\/blob\/main\/docs\/api-site\.md$/],
  ['a link to an anchor', 'See [above](#tables)', /links to #tables\. .*blob\/main\/CHANGELOG\.md#tables$/],
  ['an http link', 'See [it](http://example.com)', /links to http:\/\/example\.com\. Write an address that starts with https/],
  ['an http address', 'See http://example.com', /starts with https/],
  ['an image', 'A ![chart](https://example.com/a.png)', /has an image/],
  ['a reference link', 'See [docs][d]', /has \[d] without an address\. Write links as \[text]\(https/],
  ['a short reference link', 'See [d]', /has \[d] without an address/],
  ['a reference link without a definition', 'See [`docs`][none]', /brackets without an address/],
  ['a link that is not one', 'See [docs](javascript:x)', /brackets without an address/]
]) {
  const text = body => changelog(body).replace('[2.0.0]:', '[d]: https://example.com/d\n[2.0.0]:')
  test(`refuses ${name}, also in [Unreleased] and above the first section`, () => {
    assert.throws(() => parseChangelog(text(`### Fixed\n\n- ${entry}`)), message)
    assert.throws(() => parseChangelog(text(`${entry}\n\n### Fixed\n\n- One`)), /in \[Unreleased]/)
    assert.throws(() => parseChangelog(text(`## [2.0.0] - 2026-01-02\n\n### Fixed\n\n- ${entry}`)), /in \[2\.0\.0]/)
  })
}

test('accepts whole addresses, and brackets in code', () => {
  assert.equal(fixed('- [a](https://example.com), `cells[1][2]`, `[Unreleased]` and a [note]').sections.length, 1)
})

for (const [name, text, message] of [
  ['a version without a date', changelog('## [2.0.0]\n\n### Fixed\n\n- One'), /expected "## \[<version>] - <yyyy-mm-dd>"/],
  ['a month that does not exist', changelog('## [2.0.0] - 2026-13-45'), /\[2\.0\.0] has the date 2026-13-45/],
  ['a day that does not exist', changelog('## [2.0.0] - 2026-02-30'), /has the date 2026-02-30/],
  ['an unknown section', changelog('## [2.0.0] - 2026-01-02\n\n### Fixes\n\n- One'), /has a section "Fixes"/],
  ['an entry outside a section', changelog('## [2.0.0] - 2026-01-02\n\n- One'), /entries before its first/],
  ['a version twice', changelog(...Array(2).fill('## [2.0.0] - 2026-01-02\n\n### Fixed\n\n- One')), /two sections for \[2\.0\.0]/],
  ['no [Unreleased]', changelog().replace('## [Unreleased]', ''), /no "## \[Unreleased]"/],
  ['a mistake in [Unreleased]', changelog('### Fixes\n\n- One'), /\[Unreleased] has a section "Fixes"/],
  ['five highlights', changelog(`### Highlights\n\n${'- **A.** b\n'.repeat(5)}`), /one to four bullets/],
  ['a highlight without a title', changelog('### Highlights\n\n- A'), /one to four bullets/],
  ['empty highlights', changelog('### Highlights'), /one to four bullets/]
]) {
  test(`refuses ${name}`, () => assert.throws(() => parseChangelog(text), message))
}

const releases = (...versions) => ({ versions: versions.map(version => ({ version, date: '2026-01-02', news: [version] })), news: ['next'] })

test('shows the newest release that is not a pre-release', () => {
  assert.equal(shownRelease(releases('4.2.0-RC1', '4.10.0', '4.9.1'), '4.10.1-SNAPSHOT').version, '4.10.0')
  assert.deepEqual(shownRelease(releases('1.0.1', '1.0.0'), '1.0.1'), { version: '1.0.1', date: '2026-01-02', isFirst: false, news: ['1.0.1'] })
  assert.equal(shownRelease(releases('1.0.0', '1.0.0-RC1'), '1.0.0').isFirst, true)
})

test('previews the first release from [Unreleased]', () => {
  assert.deepEqual(shownRelease(releases('1.0.0-RC1'), '1.0.0-SNAPSHOT'), { version: '1.0.0', date: null, isFirst: true, news: ['next'] })
})

test('a release needs its section', () => {
  assert.throws(() => shownRelease(releases(), '1.0.0'), /latest release is missing, but this is 1\.0\.0/)
  assert.throws(() => shownRelease(releases('1.0.0'), '1.0.1'), /latest release is 1\.0\.0, but this is 1\.0\.1/)
})
