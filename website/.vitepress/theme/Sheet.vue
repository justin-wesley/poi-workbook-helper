<script setup>
defineProps({ sheet: { type: Object, required: true } })
</script>

<template>
  <div class="excel">
    <div class="file">orders.xlsx</div>
    <div class="scroll" tabindex="0" role="region" aria-label="The sheet that the code creates">
      <table class="sheet" :style="sheet.look">
        <caption class="hidden">
          The sheet “{{ sheet.name }}” in Excel. Its title is above an Excel table, whose headers have filter buttons.
        </caption>
        <thead>
          <tr>
            <td></td>
            <th v-for="letter in sheet.letters" :key="letter" scope="col">{{ letter }}</th>
          </tr>
        </thead>
        <tbody>
          <tr v-for="{ number, cells } in sheet.rows" :key="number">
            <th scope="row">{{ number }}</th>
            <td
              v-for="({ text, span, title, head, band, sum, number: isNumber }, column) in cells"
              :key="column"
              :colspan="span"
              :class="{ title, head, band, sum, num: isNumber }"
            >{{ text }}<span v-if="head" class="filter" aria-hidden="true">▾</span></td>
          </tr>
        </tbody>
      </table>
    </div>
    <div class="tab">{{ sheet.name }}</div>
  </div>
</template>
