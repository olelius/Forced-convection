<script setup lang="ts">
import { computed } from 'vue'
import type { Decision, Settings } from '../desktop'
import Icon from './Icon.vue'

const props = defineProps<{ decision: Decision | null; cfg?: Settings }>()
const count = computed(() => props.decision?.count ?? 0)
const percent = computed(() => props.cfg ? Math.floor(count.value * 100 / props.cfg.num) : 0)
const result = computed(() => {
  const d = props.decision
  if (!d) return '等待采样'
  if (d.stable) return '已达稳态'
  if (percent.value < 100) return '待判稳'
  if (!d.plate_ok) return '平板温度波动'
  if (!d.cylinder_ok) return '圆柱温度波动'
  if (!d.supply_ok) return '电压或动压不足'
  return '等待工况变化'
})
</script>

<template>
  <section class="box stability">
    <header class="box-title">
      <h2><Icon name="target"/>稳态监测</h2>
      <span class="flag" :class="{passed:decision?.stable}">{{ result }}</span>
    </header>
    <div class="accumulation">
      <div class="progress-dial" role="progressbar" aria-label="采样进度" :aria-valuenow="percent">
        <svg viewBox="0 0 118 118" aria-hidden="true">
          <defs><linearGradient id="progressInk" x2=".87" y2="1"><stop stop-color="#53aeff"/><stop offset="1" stop-color="#1659e6"/></linearGradient></defs>
          <circle cx="59" cy="59" r="51" fill="none" stroke="#e7eef9" stroke-width="10"/>
          <circle v-if="count" cx="59" cy="59" r="51" fill="none" stroke="url(#progressInk)"
            stroke-width="10" stroke-linecap="round" pathLength="100" :stroke-dasharray="percent+' 100'" transform="rotate(-90 59 59)"/>
        </svg>
        <strong>{{ percent }}<small>%</small></strong>
      </div>
      <div class="detail">采样进度<div class="counter"><b>{{ count }}</b> / {{ cfg?.num ?? '—' }} 点</div></div>
    </div>
    <dl class="stable-list">
      <div class="condition" :title="cfg ? '判稳阈值：&lt; '+cfg.temperature+' ℃' : ''">
        <dt>平板最大极差</dt><dd>{{ decision ? Math.max(...decision.spans).toFixed(1) : '—' }} ℃</dd>
      </div>
      <div class="condition" :title="cfg ? '判稳阈值：≤ '+cfg.temperature+' ℃' : ''">
        <dt>圆柱相邻温差</dt><dd>{{ decision?.cylinder_delta.toFixed(1) ?? '—' }} ℃</dd>
      </div>
      <div class="condition" :title="'电压变化 > '+cfg?.voltage+' V 或动压变化 > '+cfg?.pressure+' Pa'">
        <dt>工况变化</dt><dd :class="{pass:decision?.changed}"><Icon v-if="decision?.changed" name="check"/>{{ !decision?'—':decision.changed?'已满足':'未满足' }}</dd>
      </div>
    </dl>
  </section>
</template>
