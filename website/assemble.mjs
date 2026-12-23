import { fileURLToPath } from 'node:url'
import { BASE } from './lib/links.mjs'
import { assemble, problems } from './lib/site.mjs'

const folder = path => fileURLToPath(new URL(path, import.meta.url))
const site = folder(`../build/${process.argv[2] ?? 'site'}`)

assemble({ website: folder('.vitepress/dist'), api: folder('../build/api-site'), site })
const found = problems(site, BASE)
if (found.length > 0) {
  console.error(found.join('\n'))
  process.exit(1)
}
console.log(`The site is in ${site}`)
