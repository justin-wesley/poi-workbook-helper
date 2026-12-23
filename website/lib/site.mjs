import fs from 'node:fs'
import path from 'node:path'

/** Puts the website and the API documentation, below `api/`, together in the folder `site`. */
export function assemble({ website, api, site }) {
  for (const [folder, how] of [[website, 'npm run build'], [api, './gradlew apiSite']]) {
    if (!fs.existsSync(path.join(folder, 'index.html'))) throw new Error(`Run ${how} first: ${folder} has no index.html`)
  }
  if (fs.existsSync(path.join(website, 'api'))) throw new Error('The website has a page or folder "api", where the API documentation goes')
  fs.rmSync(site, { recursive: true, force: true })
  fs.cpSync(website, site, { recursive: true })
  fs.cpSync(api, path.join(site, 'api'), { recursive: true })
}

const LOADED = /<(?:script|img|source|iframe|link)\b[^>]*?\s(?:src|href)="([^"]*)"/g
const LINKED = /<a\b[^>]*?\shref="([^"]*)"/g

/**
 * What is wrong with the pages of the website: links to places that the site does not have, and files that they
 * would load from other sites. Gradle checks the links inside the API documentation.
 */
export function problems(site, base) {
  const files = fs.readdirSync(site, { recursive: true }).map(file => file.replaceAll('\\', '/')).filter(file => !file.startsWith('api/'))
  const text = file => fs.readFileSync(path.join(site, file), 'utf8')
  const pages = files.filter(file => file.endsWith('.html'))

  const target = (page, link) => {
    const { pathname, hash } = new URL(link, `https://site.invalid${base}${page}`)
    if (!pathname.startsWith(base)) return `is outside of ${base}`
    let file = path.join(site, decodeURIComponent(pathname.slice(base.length)))
    if (fs.existsSync(file) && fs.statSync(file).isDirectory()) {
      if (!pathname.endsWith('/')) return 'needs a / at its end'
      file = path.join(file, 'index.html')
    }
    if (!fs.existsSync(file)) return 'leads nowhere'
    const id = decodeURIComponent(hash.slice(1))
    return id === '' || fs.readFileSync(file, 'utf8').includes(` id="${id}"`) ? null : 'has no such id on its page'
  }
  const isOther = link => /^([a-z][a-z0-9+.-]*:|\/\/)/i.test(link) && !link.startsWith('data:')
  const found = pages.flatMap(page => {
    const html = text(page)
    const loaded = [...html.matchAll(LOADED)].map(([, link]) => link)
    const linked = [...html.matchAll(LINKED)].map(([, link]) => link).filter(link => !isOther(link))
    return [
      ...loaded.filter(isOther).map(link => `${page}: ${link} would be loaded from another site`),
      ...[...loaded.filter(link => !isOther(link) && !link.startsWith('data:')), ...linked]
        .map(link => [link, target(page, link)])
        .filter(([, problem]) => problem)
        .map(([link, problem]) => `${page}: ${link} ${problem}`)
    ]
  })
  const styles = files.filter(file => file.endsWith('.css'))
    .filter(file => /url\(["']?(https?:)?\/\/|@import/.test(text(file)))
    .map(file => `${file}: would load something from another site`)
  return [...new Set([...found, ...styles])]
}
