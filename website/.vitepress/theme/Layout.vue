<script setup>
import { computed, onMounted, ref } from 'vue'
import { useData } from 'vitepress'
import { BASE, JAVA_API, KOTLIN_API, README, RELEASES, REPOSITORY, SIBLING } from '../../lib/links.mjs'
import Home from './Home.vue'
import NotFound from './NotFound.vue'
import Releases from './Releases.vue'

const { frontmatter, isDark, page } = useData()

// The server renders the light page, so the button can only follow the reader's theme once mounted.
const mounted = ref(false)
onMounted(() => (mounted.value = true))
const otherTheme = computed(() => (mounted.value && isDark.value ? 'Light' : 'Dark'))
</script>

<template>
  <header>
    <div class="wrap">
      <a class="brand" :href="BASE">poi-workbook-helper</a>
      <!-- With a target, the browser follows the link instead of VitePress, which has no such pages. -->
      <nav aria-label="Main">
        <a :href="README">Guide</a>
        <a :href="JAVA_API" target="_self">Java API</a>
        <a :href="KOTLIN_API" target="_self">Kotlin API</a>
        <a :href="RELEASES">Releases</a>
        <a :href="REPOSITORY">GitHub</a>
      </nav>
      <button class="theme" type="button" :aria-label="`${otherTheme} theme`" @click="isDark = !isDark">
        {{ otherTheme }}
      </button>
    </div>
  </header>

  <main>
    <NotFound v-if="page.isNotFound" />
    <Home v-else-if="frontmatter.layout === 'home'" />
    <Releases v-else-if="frontmatter.layout === 'releases'" />
    <div v-else class="wrap prose"><Content /></div>
  </main>

  <footer>
    <div class="wrap">
      <a :href="JAVA_API" target="_self">Java API</a>
      <a :href="KOTLIN_API" target="_self">Kotlin API</a>
      <a :href="`${REPOSITORY}/issues`">Report a problem</a>
      <a :href="SIBLING">Also from us: junit-jupiter-params-generated</a>
    </div>
  </footer>
</template>
