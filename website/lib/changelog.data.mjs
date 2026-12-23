import fs from 'node:fs'
import { parseChangelog, shownRelease } from './changelog.mjs'
import { file, projectVersion, properties } from './project.mjs'

const changelog = file('CHANGELOG.md')

export default {
  watch: [changelog, properties],
  load() {
    const parsed = parseChangelog(fs.readFileSync(changelog, 'utf8'))
    return {
      shown: shownRelease(parsed, projectVersion()),
      earlier: parsed.earlier,
      versions: parsed.versions.map(({ news: _, ...release }) => release)
    }
  }
}
