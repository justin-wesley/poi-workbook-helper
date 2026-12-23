<script setup>
import { BASE, JAVA_API, KOTLIN_API } from '../../lib/links.mjs'
</script>

<template>
  <div class="wrap page">
    <h1>Page not found</h1>
    <p>
      Nothing is at this address. Try <a :href="BASE">the home page</a>, the
      <a :href="JAVA_API" target="_self">Java API</a> or the <a :href="KOTLIN_API" target="_self">Kotlin API</a>.
    </p>
  </div>
</template>
