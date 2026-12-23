<script setup>
import { computed, ref } from 'vue'
import { data } from '../../lib/changelog.data.mjs'
import { data as samples } from '../../lib/samples.data.mjs'
import { longDate } from '../../lib/date.mjs'
import { RELEASES } from '../../lib/links.mjs'
import { memory } from '../../lib/memory.mjs'
import CodeBox from './CodeBox.vue'
import Demo from './Demo.vue'
import SourceLink from './SourceLink.vue'

const { version, date, isFirst, news } = data.shown
const FEATURES = {
  Reports: 'From records, data classes and annotated classes, with titles, links, formats and totals',
  Tables: 'Real Excel tables with filter buttons, stripes, totals rows and calculated columns',
  Formulas: 'Refer to cells, other sheets and table columns, as in SUM(Orders[Amount])',
  Styles: 'Define a look once by name and combine it. Cells that look the same share one POI style',
  Forms: 'Drop-down lists and other validation, frozen headers, hidden columns and print setup',
  'File types': '.xlsx, streamed .xlsx, and the old .xls without tables'
}

const TOOLS = {
  Gradle: artifact => `implementation("com.wesleyhome.poi:${artifact}:${version}")`,
  Maven: artifact => `<dependency>
    <groupId>com.wesleyhome.poi</groupId>
    <artifactId>${artifact}</artifactId>
    <version>${version}</version>
</dependency>`
}
const tool = ref('Gradle')
const dependency = computed(() => TOOLS[tool.value])
</script>

<template>
  <div class="wrap hero">
    <h1>Give it your records.<br>Get a real Excel file.</h1>
    <p>
      Reports from annotated classes, or sheets built cell by cell, in Java and Kotlin. Built on Apache POI,
      without counting rows and columns.
    </p>
    <div class="actions">
      <!-- With a target, the browser follows the link instead of VitePress, and moves the keyboard focus. -->
      <a class="primary" href="#install" target="_self">Add it to your build</a>
      <span class="needs">Java 17+, Kotlin 2.2+, with Apache POI 6</span>
    </div>
  </div>

  <div class="wrap"><Demo /></div>

  <section class="wrap two">
    <div>
      <h2>What goes into your workbook</h2>
      <p>The result is an ordinary POI workbook, so you can still do anything else with POI afterwards.</p>
    </div>
    <dl class="box features">
      <div v-for="(text, name) in FEATURES" :key="name"><dt>{{ name }}</dt><dd>{{ text }}</dd></div>
    </dl>
  </section>

  <section class="wrap two">
    <div>
      <h2>Half a million rows in {{ memory.streamed }} MB</h2>
      <p>
        In a streamed workbook, streamed rows are written and then forgotten, so memory doesn’t grow with the
        number of rows. Tables, totals and reports work too.
      </p>
    </div>
    <div class="box">
      <pre tabindex="0"><code>{{ samples.streamed }}</code></pre>
      <p class="after"><SourceLink :url="samples.sources.streamed" /></p>
      <h3>Memory that was enough for 500,000 rows of 10 cells</h3>
      <dl class="bars">
        <div v-for="{ name, megabytes } in memory.bars" :key="name">
          <dt>{{ name }}</dt><dd>{{ megabytes }} MB</dd>
          <span class="barline" :style="{ width: `${(100 * megabytes) / memory.normal}%` }"></span>
        </div>
      </dl>
      <p class="after">{{ memory.measuredWith }}</p>
    </div>
  </section>

  <section class="wrap two">
    <div>
      <h2>Find a broken table before Excel does</h2>
      <p>
        Excel answers a broken table with “We found a problem with some content”. Here, an exception tells you
        about duplicate headers, overlapping tables and more.
      </p>
    </div>
    <div>
      <div class="box">
        <pre tabindex="0"><code>{{ samples.broken.code }}</code></pre>
        <p class="after"><SourceLink :url="samples.sources.brokenTable" /></p>
      </div>
      <div class="box">
        <pre tabindex="0"><code class="err">{{ samples.broken.exception }}:
{{ samples.broken.message }}</code></pre>
      </div>
    </div>
  </section>

  <section id="install" class="wrap two">
    <div>
      <h2>Add it to your build</h2>
      <p>You need only one of the two. The Kotlin module brings the Java library with it.</p>
      <div class="actions">
        <div class="seg" role="group" aria-label="Build tool">
          <button v-for="(_, name) in TOOLS" :key="name" type="button" :aria-pressed="tool === name" @click="tool = name">
            {{ name }}
          </button>
        </div>
      </div>
    </div>
    <div>
      <CodeBox title="For Java" :code="dependency('poi-workbook-helper')" />
      <CodeBox title="For Kotlin" :code="dependency('poi-workbook-helper-kotlin')" />
    </div>
  </section>

  <section class="wrap two">
    <div>
      <h2>{{ isFirst ? `The first release: ${version}` : `New in ${version}` }}</h2>
      <p v-if="date === null">Not released yet.</p>
      <p v-else-if="isFirst">Now on Maven Central, for Java and Kotlin. Released {{ longDate(date) }}.</p>
      <p v-else>Released {{ longDate(date) }}.</p>
      <div v-if="date !== null" class="actions">
        <a :href="`${RELEASES}#v${version}`">{{ isFirst ? 'Everything it can do' : 'All release notes' }}</a>
      </div>
    </div>
    <ul v-if="news.length > 0" class="notes">
      <li v-for="({ title, text }, index) in news" :key="index">
        <strong v-if="title" v-html="title"></strong>
        <span v-if="text" v-html="text"></span>
      </li>
    </ul>
  </section>
</template>
