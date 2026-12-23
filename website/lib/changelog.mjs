import MarkdownIt from 'markdown-it'
import { MAIN, REPOSITORY } from './links.mjs'

const SECTIONS = ['Highlights', 'Upgrade notes', 'Added', 'Changed', 'Fixed', 'Build and docs']
const CLOSING = 'Earlier versions'
const FALLBACK_COUNT = 4
const GA = /^\d+\.\d+\.\d+$/

// Without `html`, text such as <T> is escaped instead of becoming a tag.
const markdown = new MarkdownIt({ html: false, linkify: true })
// Links only what has a scheme: README.md would otherwise become a link to a Moldovan site.
markdown.linkify.set({ fuzzyLink: false, fuzzyEmail: false })

markdown.core.ruler.after('linkify', 'issues', ({ tokens, Token }) => {
  for (const block of tokens) {
    if (block.type !== 'inline') continue
    let linkDepth = 0
    block.children = block.children.flatMap(token => {
      if (token.type === 'link_open') linkDepth++
      if (token.type === 'link_close') linkDepth--
      if (token.type !== 'text' || linkDepth > 0) return token
      return token.content.split(/(?<![\w&/])#(\d+)\b/).flatMap((part, index) => {
        const text = new Token('text', '', 0)
        text.content = index % 2 === 1 ? `#${part}` : part
        if (index % 2 === 0) return part === '' ? [] : text
        const open = new Token('link_open', 'a', 1)
        open.attrSet('href', `${REPOSITORY}/issues/${part}`)
        return [open, text, new Token('link_close', 'a', -1)]
      })
    })
  }
})

// VitePress's router would otherwise try to open links to the API docs as pages of its own.
markdown.renderer.rules.link_open = (tokens, index, options, env, self) => {
  tokens[index].attrSet('target', '_self')
  return self.renderToken(tokens, index, options)
}

function linkTargets(text) {
  return new Map([...text.matchAll(/^\[([^\]]+)]: (\S+)$/gm)].map(([, label, url]) => [label, url]))
}

function splitAt(text, prefix) {
  const [before, ...blocks] = `\n${text}`.split(`\n${prefix}`)
  return {
    before: before.trim(),
    blocks: blocks.map(block => {
      const end = block.indexOf('\n')
      const heading = end < 0 ? block : block.slice(0, end)
      return { heading: heading.trim(), body: end < 0 ? '' : block.slice(end + 1).trim() }
    })
  }
}

/** The bold title and the remaining text of each top-level bullet; `title` is null without one. */
function bullets(body) {
  const tokens = markdown.parse(body, {})
  const starts = tokens.flatMap(({ type, level }, index) => (type === 'list_item_open' && level === 1 ? [index] : []))
  const render = children => markdown.renderer.renderInline(children, markdown.options, {}).trim()
  return starts.map(start => {
    const children = tokens[start + 2].children ?? []
    const from = children.findIndex(({ type, content }) => type !== 'text' || content !== '')
    if (children[from]?.type !== 'strong_open') return { title: null, text: render(children) }
    const to = children.findIndex(({ type }) => type === 'strong_close')
    return {
      title: render(children.slice(from + 1, to)).replace(/\.$/, ''),
      text: render(children.slice(to + 1))
    }
  })
}

const plainText = children =>
  children.map(({ type, content }) => (type === 'softbreak' ? ' ' : type === 'image' ? '' : content)).join('')

/** The entries go to GitHub's release notes and to this site as well, where only whole addresses lead to the same place. */
function checkLinks(version, body, labels) {
  for (const { children } of markdown.parse(body, {}).filter(({ type }) => type === 'inline')) {
    const text = plainText(children)
    const fail = problem => {
      const entry = text.length > 80 ? `${text.slice(0, 80)}…` : text
      throw new Error(`CHANGELOG.md: in [${version}], the entry "${entry}" ${problem}`)
    }
    if (children.some(({ type }) => type === 'image')) fail('has an image. Write a link to it instead')
    for (const token of children.filter(({ type }) => type === 'link_open')) {
      const href = token.attrGet('href')
      if (/^https:\/\//i.test(href)) continue
      const isOnlyPath = !/^[a-z][a-z0-9+.-]*:/i.test(href)
      const whole = isOnlyPath ? `the whole address, such as ${new URL(href, `${MAIN}CHANGELOG.md`)}` : 'an address that starts with https://'
      fail(`links to ${href}. Write ${whole}`)
    }
    // What is left of brackets is no link, or needs a definition, which the release notes on GitHub don't have.
    const brackets = plainText(children.map(token => (token.type === 'code_inline' ? { content: 'code' } : token)))
    const [, label] = [...brackets.matchAll(/\[([^\]]+)]/g)].find(([, name]) => labels.has(name)) ?? []
    if (label !== undefined || /][[(]/.test(brackets)) {
      fail(`has ${label ? `[${label}]` : 'brackets'} without an address. Write links as [text](https://…), and put other brackets into backticks`)
    }
  }
}

const isDate = text => {
  const date = new Date(`${text}T00:00:00Z`)
  return !Number.isNaN(date.getTime()) && date.toISOString().startsWith(text)
}

function parseVersion({ heading, body }, links) {
  const match = heading.match(/^\[(\d+\.\d+\.\d+(?:[.-][0-9A-Za-z]+)*)] - (\d{4}-\d{2}-\d{2})$/)
  if (!match) {
    throw new Error(`CHANGELOG.md: expected "## [<version>] - <yyyy-mm-dd>", but found "## ${heading}"`)
  }
  const [, version, date] = match
  if (!isDate(date)) throw new Error(`CHANGELOG.md: [${version}] has the date ${date}, which does not exist`)
  return { version, date, link: links.get(version) ?? null, ...parseEntries(version, body, links) }
}

function parseEntries(version, body, links) {
  checkLinks(version, body, links)
  const { before, blocks } = splitAt(body, '### ')
  // A list there would be entries whose section is missing.
  if (/^[-*] /m.test(before)) {
    throw new Error(`CHANGELOG.md: [${version}] has entries before its first "### " section`)
  }
  const intro = markdown.render(before)
  const unknown = blocks.find(({ heading }) => !SECTIONS.includes(heading))
  if (unknown) {
    throw new Error(
      `CHANGELOG.md: [${version}] has a section "${unknown.heading}". Use one of: ${SECTIONS.join(', ')}`
    )
  }
  const highlights = blocks.find(({ heading }) => heading === 'Highlights')
  if (highlights) {
    const lines = bullets(highlights.body)
    if (lines.length < 1 || lines.length > 4 || lines.some(({ title }) => title === null)) {
      throw new Error(
        `CHANGELOG.md: the Highlights of [${version}] have to be one to four bullets that start with a bold title`
      )
    }
    return { intro, sections: render(blocks), news: lines }
  }
  const entries = blocks.flatMap(({ body: list }) => bullets(list))
  const titled = entries.filter(({ title }) => title !== null).map(({ title }) => ({ title, text: '' }))
  const news = (titled.length > 0 ? titled : entries).slice(0, FALLBACK_COUNT)
  return { intro, sections: render(blocks), news }
}

const render = blocks => blocks.map(({ heading, body }) => ({ title: heading, html: markdown.render(body) }))

/**
 * The released versions, newest first. [Unreleased] is checked by the same rules, so a mistake in it
 * fails the pull request that makes it instead of the release. Only its news are returned, for `shownRelease`.
 */
export function parseChangelog(text) {
  const links = linkTargets(text)
  const { blocks } = splitAt(text.replace(/\r\n/g, '\n').replace(/^\[[^\]]+]: .*$/gm, ''), '## ')
  const unreleased = blocks.find(({ heading }) => heading === '[Unreleased]')
  if (!unreleased) throw new Error('CHANGELOG.md has no "## [Unreleased]" section')
  const { news } = parseEntries('Unreleased', unreleased.body, links)

  const closing = blocks.find(({ heading }) => heading === CLOSING)
  const versions = blocks
    .filter(block => block !== unreleased && block !== closing)
    .map(block => parseVersion(block, links))
  const repeated = versions.find(({ version }, index) => versions.findIndex(v => v.version === version) !== index)
  if (repeated) throw new Error(`CHANGELOG.md has two sections for [${repeated.version}]`)
  return { versions, news, earlier: closing ? markdown.render(closing.body) : '' }
}

const newestFirst = (a, b) => {
  const [left, right] = [a, b].map(({ version }) => version.split('.').map(Number))
  return right[0] - left[0] || right[1] - left[1] || right[2] - left[2]
}

/**
 * What the home page shows as the current release: the newest one that isn't a pre-release. Before the
 * first, that is a preview from [Unreleased] without a date. The release's own build must find its section.
 */
export function shownRelease({ versions, news }, projectVersion) {
  const releases = versions.filter(({ version }) => GA.test(version)).sort(newestFirst)
  const [latest] = releases
  if (GA.test(projectVersion) && latest?.version !== projectVersion) {
    throw new Error(`CHANGELOG.md: the latest release is ${latest?.version ?? 'missing'}, but this is ${projectVersion}`)
  }
  if (!latest) return { version: projectVersion.replace(/-.*/, ''), date: null, isFirst: true, news }
  return { version: latest.version, date: latest.date, isFirst: releases.length === 1, news: latest.news }
}
