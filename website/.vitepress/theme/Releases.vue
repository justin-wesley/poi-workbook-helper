<script setup>
import { data } from '../../lib/changelog.data.mjs'
import { longDate } from '../../lib/date.mjs'
</script>

<template>
  <div class="wrap page releases">
    <h1>Release notes</h1>
    <nav v-if="data.versions.length > 0" class="versions" aria-label="Versions">
      <a v-for="{ version } in data.versions" :key="version" :href="`#v${version}`" target="_self">{{ version }}</a>
    </nav>
    <p v-else>There is no release yet.</p>
    <div>
      <article v-for="{ version, date, link, intro, sections } in data.versions" :key="version">
        <h2 :id="`v${version}`"><a :href="`#v${version}`" target="_self">{{ version }}</a></h2>
        <p class="meta">
          <span>{{ longDate(date) }}</span>
          <a v-if="link" :href="link">{{ link.includes('/compare/') ? 'Code changes' : 'On GitHub' }}</a>
        </p>
        <div v-if="intro" class="prose" v-html="intro"></div>
        <section v-for="{ title, html } in sections" :key="title">
          <h3>{{ title }}</h3>
          <div class="prose" v-html="html"></div>
        </section>
      </article>
      <article v-if="data.earlier">
        <h2>Earlier versions</h2>
        <div class="prose" v-html="data.earlier"></div>
      </article>
    </div>
  </div>
</template>
