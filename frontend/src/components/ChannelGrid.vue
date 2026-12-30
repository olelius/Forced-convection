<script setup lang="ts">
import { computed } from 'vue'
import { channelName, type Frame, type Sample, type Decision } from '../desktop'
import Icon from './Icon.vue'

const props = defineProps<{
  selected: number
  frame: Frame | null
  samples: Sample[]
  decision: Decision | null
}>()
defineEmits<{ pick: [index: number] }>()

/** 小图仅显示最近 60 组真实读数，趋势放大不影响主图或稳态窗口。 */
const sparklines = computed(() => {
  const subset = props.samples.slice(-60)
  return Array.from({ length: 16 }, (_, i) => {
    if (subset.length < 2) return ''
    const values = subset.map(point => point[2][i])
    const min = Math.min(...values)
    const range = Math.max(Math.max(...values) - min, 0.4)
    return values.map((t, n) => (n ? 'L' : 'M') + (70 * n / (values.length - 1)).toFixed(1)
      + ' ' + (16 - (t - min) * 13 / range).toFixed(1)).join('')
  })
})
</script>

<template>
  <section class="box channels">
    <header class="box-title">
      <h2><Icon name="grid"/>通道温度</h2>
    </header>
    <div class="thermal">
      <button v-for="(line, i) in sparklines" :key="i" class="channel"
        :aria-pressed="selected === i" :data-channel="i" @click="$emit('pick', i)"
        :title="decision ? '当前窗口极差 ' + decision.spans[i].toFixed(1) + ' ℃' : '等待采样'">
        <span class="channel-line">
          {{ channelName(i) }}
          <svg class="micro" viewBox="0 0 70 20" preserveAspectRatio="none" aria-hidden="true">
            <template v-if="line">
              <path :d="line + 'V20H0Z'" fill="currentColor" fill-opacity=".10"/>
              <path :d="line" fill="none" stroke="currentColor" stroke-width="1.45" vector-effect="non-scaling-stroke"/>
            </template>
            <path v-else d="M0 10 H70" stroke="#b4c5d9" stroke-dasharray="3 3"/>
          </svg>
        </span>
        <span class="ch-temp">{{ frame?.temperatures[i] ?? '—' }}<span class="unit">℃</span></span>
      </button>
    </div>
  </section>
</template>
