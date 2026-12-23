import fs from 'node:fs'
import { defineConfig } from 'vitepress'
import { BASE } from '../lib/links.mjs'

const [, darkColors] = fs.readFileSync(new URL('./theme/style.css', import.meta.url), 'utf8').match(/^\.dark \{([^}]+)}/m)

export default defineConfig({
  base: BASE,
  title: 'poi-workbook-helper',
  titleTemplate: ':title | poi-workbook-helper',
  description: 'Excel workbooks from records and annotated classes, or built cell by cell, in Java and Kotlin. Built on Apache POI.',
  lang: 'en',
  head: [
    ['link', { rel: 'icon', type: 'image/svg+xml', href: `${BASE}favicon.svg` }],
    // Without JavaScript, the buttons do nothing, and the page shows the Kotlin code and Gradle. Only a script adds the class `dark`.
    ['noscript', {}, `<style>
      .theme, .bar, .seg, .copy { display: none !important; }
      @media (prefers-color-scheme: dark) { :root:root {${darkColors}} }
    </style>`]
  ]
})
