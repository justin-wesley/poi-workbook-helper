<script setup>
defineProps({ url: { type: String, required: true } })
</script>

<template>
  <a :href="url">All of {{ url.split('/').at(-1) }}, with its imports</a>
</template>
