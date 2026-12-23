<script setup>
import { computed, ref } from 'vue'
import { data } from '../../lib/samples.data.mjs'
import Sheet from './Sheet.vue'
import SourceLink from './SourceLink.vue'

const STEPS = [
  {
    label: 'Plain report',
    why: 'Each property becomes a column, in an Excel table with filter buttons. Dates and prices get their format.'
  },
  {
    label: 'Calculated column',
    why: 'One annotation adds a column that Excel calculates, so it stays right when somebody changes a quantity.'
  },
  {
    label: 'With totals',
    why: 'The totals row is a real one: Excel recalculates it, also when you filter the table.'
  }
]
const LANGUAGES = { kotlin: 'Kotlin', java: 'Java' }

const step = ref(2)
const language = ref('kotlin')
const code = computed(() => data.code[language.value][step.value])
</script>

<template>
  <section class="demo" aria-label="Demo">
    <div class="bar">
      <div class="seg" role="group" aria-label="What the report has">
        <button v-for="({ label }, index) in STEPS" :key="label" type="button" :aria-pressed="step === index" @click="step = index">
          {{ label }}
        </button>
      </div>
      <div class="seg" role="group" aria-label="Language">
        <button v-for="(label, key) in LANGUAGES" :key="key" type="button" :aria-pressed="language === key" @click="language = key">
          {{ label }}
        </button>
      </div>
    </div>

    <div class="split">
      <pre class="src" tabindex="0"><code><span
        v-for="({ text, isNew }, index) in code"
        :key="index"
        class="line"
        :class="{ new: isNew }"
      >{{ text }}</span></code></pre>
      <div class="result"><Sheet :sheet="data.sheets[step]" /></div>
    </div>

    <div class="why">
      <p aria-live="polite">{{ STEPS[step].why }}</p>
      <SourceLink :url="data.sources[language][step]" />
    </div>
  </section>
</template>
