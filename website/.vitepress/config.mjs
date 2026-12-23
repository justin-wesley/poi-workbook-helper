import { defineConfig } from 'vitepress'
import { BASE } from '../lib/links.mjs'

export default defineConfig({
  base: BASE,
  title: 'poi-workbook-helper',
  titleTemplate: ':title | poi-workbook-helper',
  description: 'Excel workbooks from records and annotated classes, or built cell by cell, in Java and Kotlin. Built on Apache POI.',
  lang: 'en',
  head: [
    ['link', { rel: 'icon', type: 'image/svg+xml', href: `${BASE}favicon.svg` }],
    // These buttons do nothing without JavaScript. The page then shows the Kotlin code and Gradle.
    ['noscript', {}, '<style>.theme, .bar, .seg, .copy { display: none !important; }</style>']
  ]
})
