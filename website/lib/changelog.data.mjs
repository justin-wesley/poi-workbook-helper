import fs from 'node:fs'
import { fileURLToPath } from 'node:url'
import { parseChangelog, shownRelease } from './changelog.mjs'

const file = path => fileURLToPath(new URL(`../../${path}`, import.meta.url))
const changelog = file('CHANGELOG.md')
const properties = file('gradle.properties')

export default {
  watch: [changelog, properties],
  load() {
    const parsed = parseChangelog(fs.readFileSync(changelog, 'utf8'))
    const version = fs.readFileSync(properties, 'utf8').match(/^version=(\S+)/m)[1]
    return {
      shown: shownRelease(parsed, version),
      earlier: parsed.earlier,
      versions: parsed.versions.map(({ news: _, ...release }) => release)
    }
  }
}
