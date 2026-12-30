<script setup lang="ts">
import type { Frame } from '../desktop'
import Icon from './Icon.vue'

defineProps<{ frame: Frame | null }>()
const meters = [
  ['voltage','加热电压','V','#2966d8'], ['current','加热电流','A','#7054d5'],
  ['power','加热功率','W','#d67212'], ['pressure','动压','Pa','#008477'],
  ['inlet','来流温度','℃','#2274cd'], ['room','室温','℃','#237d99'],
  ['cylinder','圆柱温度','℃','#d65537'],
] as const
</script>

<template>
  <dl class="box readings" aria-label="实时读数">
    <div v-for="[key, name, unit, color] of meters" :key="key" class="reading">
      <dt><Icon :name="key" :style="{color}"/>{{ name }}</dt>
      <dd><strong>{{ frame?.[key] ?? '—' }}</strong><span class="unit">{{ unit }}</span></dd>
    </div>
  </dl>
</template>
