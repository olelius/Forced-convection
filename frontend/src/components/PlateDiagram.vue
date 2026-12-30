<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref } from 'vue'
import { channelName } from '../desktop'
import { plateGeometry } from '../plate'
import Icon from './Icon.vue'

const props = defineProps<{ values?: string[]; selected: number }>()
defineEmits<{ pick: [index: number] }>()
const host = ref<HTMLDivElement>()
const size = ref({ w: 800, h: 290 })
const geom = computed(() => plateGeometry(size.value.w, size.value.h))
const observer = new ResizeObserver(([entry]) => {
  const { width, height } = entry.contentRect
  if (width && height) size.value = {w: width, h: height}
})
onMounted(() => observer.observe(host.value!))
onBeforeUnmount(() => observer.disconnect())

/** 使用当帧实测范围着色，空载为中性板面。色带仅指示相对高低。 */
const scale = computed(() => {
  const values = props.values?.map(Number) ?? []
  const min = Math.min(...values)
  const max = Math.max(...values)
  const stops = values.map((t, i) => {
    const v = max > min ? (t-min)/(max-min) : 0.5
    const ramp = [[72,167,198],[107,202,186],[235,219,129],[250,175,80],[227,104,61]]
    const j = Math.min(3, Math.floor(v*4))
    const rgb = ramp[j].map((a,k) => Math.round(a+(ramp[j+1][k]-a)*(4*v-j)))
    return {offset: .077+.854*i/15, color: 'rgb('+rgb.join(',')+')'}
  })
  return { min, max, stops }
})
</script>

<template>
  <section class="box plate">
    <header class="box-title">
      <h2>
        <Icon name="plate"/>平板测点分布
        <span class="map-info" tabindex="0" aria-label="测点位置示意" aria-describedby="map-note">
          <Icon name="info"/>
          <span id="map-note" role="tooltip">测点位置仅作示意，接线以实物为准。</span>
        </span>
      </h2>
      <div v-if="values && scale.min!==scale.max" class="scale">
        {{ scale.min.toFixed(1) }} ℃<i/>{{ scale.max.toFixed(1) }} ℃
      </div>
    </header>
    <div ref="host" class="diagram">
      <svg :viewBox="'0 0 '+size.w+' '+size.h" role="group" aria-label="平板通道示意，编号不代表实物接线">
        <defs>
          <linearGradient id="thermalFace" x1=".02" x2=".99" y1=".7" y2=".53">
            <template v-if="values">
              <stop v-for="s in scale.stops" :key="s.offset" :offset="s.offset" :stop-color="s.color"/>
            </template>
            <template v-else>
              <stop stop-color="#8cbcd3"/><stop offset=".48" stop-color="#c1d8e4"/><stop offset="1" stop-color="#93b9d3"/>
            </template>
          </linearGradient>
          <linearGradient id="plateRim" href="#thermalFace" />
        </defs>
        <g v-html="geom.body"/>
        <g v-for="(pt,i) in geom.probes" :key="i" role="button" class="probe"
          :class="{active:i===selected}" :aria-pressed="i===selected" tabindex="0" :data-probe="i"
          :aria-label="channelName(i)+' '+(values ? values[i]+' 摄氏度':'等待采样')"
          @click="$emit('pick',i)" @keydown.enter.prevent="$emit('pick',i)" @keydown.space.prevent="$emit('pick',i)">
          <title>查看 {{channelName(i)}} 趋势</title>
          <path :d="pt.path" fill="none" stroke="currentColor" :stroke-width="i===selected ? 2 : 1.2"/>
          <circle :cx="pt.lx" :cy="pt.p" r="2.2" fill="currentColor"/>
          <circle :cx="pt.x" :cy="pt.y" r="10" fill="transparent"/>
          <circle v-if="selected===i" :cx="pt.x" :cy="pt.y" :r="geom.radius*2.15" fill="#155ce332" stroke="#155ce3"/>
          <circle class="sensor" :cx="pt.x" :cy="pt.y" :r="geom.radius" stroke-width="1.6"/>
          <circle :cx="pt.x" :cy="pt.y" :r="geom.radius*.4" fill="currentColor"/>
          <rect class="sign" :x="pt.lx-geom.labelW/2" :y="pt.ly-geom.labelH/2"
            :width="geom.labelW" :height="geom.labelH" rx="8"/>
          <text :x="pt.lx" :y="pt.ly-geom.fs*.79-1" :font-size="geom.fs">{{channelName(i)}}</text>
          <text class="probe-temp" :x="pt.lx" :y="pt.ly+geom.fs*.72+1" :font-size="geom.fs+4">
            {{values ? values[i]+'°' : '—'}}
          </text>
        </g>
      </svg>
    </div>
  </section>
</template>
