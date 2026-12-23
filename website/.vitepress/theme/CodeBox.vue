<script setup>
import { ref } from 'vue'

const props = defineProps({ title: { type: String, required: true }, code: { type: String, required: true } })
const label = ref('Copy')

async function copy() {
  // Only pages from https or localhost have a clipboard.
  const written = navigator.clipboard?.writeText(props.code) ?? Promise.reject()
  label.value = await written.then(() => 'Copied', () => 'Copy failed')
  setTimeout(() => (label.value = 'Copy'), 1500)
}
</script>

<template>
  <div class="box">
    <div class="boxhead">
      {{ title }}
      <button class="copy" type="button" :aria-label="`${label}: ${title}`" @click="copy">{{ label }}</button>
    </div>
    <pre tabindex="0"><code>{{ code }}</code></pre>
  </div>
</template>
