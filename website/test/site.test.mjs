import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { test } from 'node:test'
import { assemble, problems } from '../lib/site.mjs'

const folder = t => {
  const created = fs.mkdtempSync(path.join(os.tmpdir(), 'site-test-'))
  t.after(() => fs.rmSync(created, { recursive: true }))
  return created
}

const write = (root, files) => {
  for (const [name, text] of Object.entries(files)) {
    fs.mkdirSync(path.dirname(path.join(root, name)), { recursive: true })
    fs.writeFileSync(path.join(root, name), text)
  }
  return root
}

test('puts the API documentation below api and removes what was there before', t => {
  const root = write(folder(t), { 'web/index.html': 'home', 'api-site/index.html': 'api', 'api-site/java/index.html': 'java', 'site/old.html': '' })
  const paths = { website: path.join(root, 'web'), api: path.join(root, 'api-site'), site: path.join(root, 'site') }
  assemble(paths)
  assert.equal(fs.readFileSync(path.join(root, 'site/index.html'), 'utf8'), 'home')
  assert.equal(fs.readFileSync(path.join(root, 'site/api/java/index.html'), 'utf8'), 'java')
  assert.ok(!fs.existsSync(path.join(root, 'site/old.html')))
})

test('needs both parts', t => {
  const root = write(folder(t), { 'web/index.html': 'home' })
  const paths = { website: path.join(root, 'web'), api: path.join(root, 'api-site'), site: path.join(root, 'site') }
  assert.throws(() => assemble(paths), /Run \.\/gradlew apiSite first/)
})

test('accepts links to pages, folders, ids and other sites', t => {
  const site = write(folder(t), {
    'index.html': '<link href="/base/style.css"><a href="/base/">1</a><a href="/base/api/java/">2</a><a target="_self" href="#here">3</a>' +
      '<a href="/base/sub/#there">4</a><a href="https://example.com/x">5</a><p id="here">',
    'sub/index.html': '<h2 id="there">',
    'style.css': 'a { background: url(/base/x.png) }',
    'api/java/index.html': '<a href="broken">'
  })
  assert.deepEqual(problems(site, '/base/'), [])
})

for (const [name, html, problem] of [
  ['a missing page', '<a href="/base/no/">', '/base/no/ leads nowhere'],
  ['a missing relative page', '<a href="no.html">', 'no.html leads nowhere'],
  ['a missing id', '<a href="#no">', '#no has no such id on its page'],
  ['a link without the base', '<a href="/releases/">', '/releases/ is outside of /base/'],
  ['a folder without a slash', '<a href="/base/sub">', '/base/sub needs a / at its end'],
  ['a script of another site', '<script async src="https://example.com/x.js">', 'https://example.com/x.js would be loaded from another site'],
  ['a style of another site', '<link rel="stylesheet" href="//example.com/x.css">', '//example.com/x.css would be loaded from another site']
]) {
  test(`finds ${name}`, t => {
    assert.deepEqual(problems(write(folder(t), { 'index.html': html, 'sub/index.html': '' }), '/base/'), [`index.html: ${problem}`])
  })
}

test('finds a font of another site', t => {
  const site = write(folder(t), { 'x.css': '@font-face { src: url("https://example.com/x.woff2") }' })
  assert.deepEqual(problems(site, '/'), ['x.css: would load something from another site'])
})
