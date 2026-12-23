import fs from 'node:fs'
import { fileURLToPath } from 'node:url'
import { MAIN, REPOSITORY } from './links.mjs'

export const file = path => fileURLToPath(new URL(`../../${path}`, import.meta.url))
export const properties = file('gradle.properties')
export const projectVersion = () => fs.readFileSync(properties, 'utf8').match(/^version=(\S+)/m)[1]

/** Where GitHub shows a file: at the tag in a release, so that it stays as the page shows it. */
export const sourceUrl = (path, version) => (version.endsWith('-SNAPSHOT') ? MAIN : `${REPOSITORY}/blob/v${version}/`) + path
