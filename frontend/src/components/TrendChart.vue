<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, watch } from 'vue'
import { init, type ECharts, type ComposeOption } from 'echarts/core'
import { LineChart, type LineSeriesOption } from 'echarts/charts'
import { GridComponent, TooltipComponent, DataZoomInsideComponent, type GridComponentOption,
  type TooltipComponentOption, type DataZoomComponentOption } from 'echarts/components'
import { CanvasRenderer } from 'echarts/renderers'
import { use } from 'echarts/core'
import { channelName, formatTime, type Sample } from '../desktop'
import Icon from './Icon.vue'

use([LineChart, GridComponent, TooltipComponent, DataZoomInsideComponent, CanvasRenderer])
type Options = ComposeOption<LineSeriesOption | GridComponentOption | TooltipComponentOption | DataZoomComponentOption>
const props = defineProps<{ samples: Sample[]; selected: number }>()
const emit = defineEmits<{ pick: [index: number]; save: [png: string] }>()
const tabs = ['温度', '分布', '功率', '动压']
const mode = ref(0)
const large = ref(false)
const plot = ref<HTMLDivElement>()
const hidden = ref<string[]>([])
let chart: ECharts | undefined
let range = {start:0,end:100}
const colors = ['#00877f', '#175fe7', '#e57925', '#8657dc']

// 固定三路参照与当前测点并列，重复选中参照路时补回 CH06。
const series = computed(() => {
  if (mode.value === 1) return [{name:'通道温度',color:colors[1],index:-1}]
  if (mode.value === 2) return [{name:'加热功率',color:colors[1],index:-1}]
  if (mode.value === 3) return [{name:'动压',color:colors[0],index:-1}]
  const indices = [0,5,10,15]
  if (!indices.includes(props.selected)) indices[1] = props.selected
  return indices.map((index,i) => ({name:channelName(index),color:colors[i],index}))
})
const unit = computed(() => ['℃','℃','W','Pa'][mode.value])

function toggleLine(name:string) {
  if (series.value.length === 1) return
  if (hidden.value.includes(name)) hidden.value = hidden.value.filter(n => n !== name)
  else if (hidden.value.length < series.value.length-1) hidden.value = [...hidden.value, name]
}

/** 只绘制 Python 返回的真实帧；没有数据时保留空坐标轴，不伪造温度。 */
function paint() {
  if (!chart) return
  const samples = props.samples
  const latest = samples[samples.length - 1]
  const distribution = mode.value === 1
  const zoomable = large.value && !distribution && samples.length>2
  const width = chart.getWidth()
  const size = Math.max(11,Math.min(15,Math.round(width/81)))
  const gridColor = '#e0e9f3'
  const digits = mode.value === 2 ? 2 : mode.value === 3 ? 0 : 1
  const xMax = latest ? Math.ceil(latest[1]) : 60
  const step = Math.max(1, Math.ceil((xMax - (samples[0]?.[1] ?? 0)) / (width<720 ? 5 : 7)))
  const lines: LineSeriesOption[] = series.value.filter(s=>!hidden.value.includes(s.name)).map(item=>{
    const data = distribution ? (latest?.[2] ?? []).map((v,i)=>[i+1, v]) :
      samples.map(sample=>[sample[1], mode.value===2 ? sample[3] :
        mode.value===3 ? sample[4] : sample[2][item.index]])
    return {
      name: item.name, type: 'line', data,
      smooth: false, showSymbol: distribution || samples.length===1,
      symbol:'circle', symbolSize: distribution ? 7 : 5, sampling:'lttb',
      itemStyle: {color:item.color, borderWidth:1.5, borderColor:'#fff'},
      lineStyle: {width: item.index===props.selected || mode.value ? 2.5 : 1.95, color:item.color},
      areaStyle: mode.value ? {opacity:0.07,color:item.color} : undefined,
      endLabel: { show: !distribution && width>510, color:item.color,fontSize:size+1,fontWeight:600,
        formatter:p=>Number((p.value as number[])[1]).toFixed(digits) },
      labelLayout:{moveOverlap:'shiftY'},
      emphasis:{focus:'series'},
    }
  })
  const opts: Options = {
    animation:false,
    textStyle:{fontFamily:'Segoe UI, Microsoft YaHei UI, sans-serif'},
    grid:{top:14,bottom:28,left:56,right:distribution||width<=510?24:57},
    dataZoom:zoomable ? [{type:'inside',xAxisIndex:0,minValueSpan:1,...range}] : [],
    tooltip:{trigger:'axis',confine:true,renderMode:'richText',transitionDuration:0,
      axisPointer:{type:'line',label:{formatter:p=>distribution ? channelName(Number(p.value)-1) : formatTime(Number(p.value))}},
      valueFormatter:v=>Number(v).toFixed(digits)+' '+unit.value,
    },
    xAxis:{
      type:'value', min:distribution?1:Math.floor(samples[0]?.[1] ?? 0),
      max:distribution?16:Math.max(xMax,1), interval:distribution?1:zoomable?undefined:step,
      minInterval:1,
      axisLabel:{fontSize:size,color:'#5a708d',hideOverlap:true,formatter:(v:number)=>
        distribution ? channelName(v-1) : formatTime(v,true)},
      axisLine:{show:false},axisTick:{show:false},
      splitLine:{show:!distribution,lineStyle:{color:'#eff3f9'}},
    },
    yAxis:{
      type:'value',scale:true,splitNumber:5,minInterval:digits===0?1:1/10**digits,
      min:latest?undefined:0,max:latest?undefined:mode.value===3?150:50,
      axisLabel:{fontSize:size, color:'#5a708d',hideOverlap:true,formatter:(v:number)=>String(v)},
      axisLine:{show:false},axisTick:{show:false},
      splitLine:{lineStyle:{type:'dashed',color:gridColor}},
    },
    series:lines,
  }
  // 隐藏窗口可能暂停 requestAnimationFrame，初次绘制必须立即创建画布。
  chart.setOption(opts,{notMerge:true,lazyUpdate:!!latest})
}

function selectMode(i:number) {
  hidden.value=[]
  range={start:0,end:100}
  mode.value=i
}
function showTemperature() {
  selectMode(0)
}
defineExpose({showTemperature})
const resize = new ResizeObserver(()=>{chart?.resize();paint()})
function closeZoom(ev:KeyboardEvent) {
  if (ev.key==='Escape') large.value=false
}
function saveImage() {
  if (!chart) return
  // 图例在原生 DOM 中，单独截取绘图画布会丢失通道和单位。导出时合并页眉。
  const density = Math.min(2, 4096/chart.getWidth())
  const graph = chart.renderToCanvas({pixelRatio:density,backgroundColor:'#fff'})
  const copy = document.createElement('canvas')
  copy.width = graph.width
  copy.height = graph.height + Math.ceil(94*density)
  const pen = copy.getContext('2d')!
  pen.fillStyle='#fff'
  pen.fillRect(0,0,copy.width,copy.height)
  pen.drawImage(graph,0,Math.round(58*density))
  pen.scale(density,density)
  pen.fillStyle='#142744'
  pen.font='600 18px "Microsoft YaHei UI", sans-serif'
  pen.fillText(['温度趋势','平板温度分布','加热功率','动压'][mode.value]+' / '+unit.value,18,35)
  pen.font='14px "Microsoft YaHei UI", sans-serif'
  let x=200
  for (const item of series.value.filter(s=>!hidden.value.includes(s.name))) {
    pen.fillStyle=item.color
    pen.fillRect(x,28,20,3)
    pen.fillStyle='#304561'
    pen.fillText(item.name,x+26,35)
    x+=104
  }
  pen.textAlign='center'
  pen.fillText(mode.value===1?'平板通道':'运行时间',chart.getWidth()/2,copy.height/density-10)
  emit('save',copy.toDataURL('image/png'))
}
watch(large,()=>{range={start:0,end:100}})
watch([()=>props.samples,()=>props.selected,mode,hidden,large],paint,{flush:'post'})
onMounted(()=>{
  chart=init(plot.value!)
  chart.on('datazoom',()=>{
    const zoom = (chart?.getOption().dataZoom as {start:number; end:number}[])?.[0]
    if (zoom) range={start:zoom.start,end:zoom.end}
  })
  chart.on('click', (e)=>{if(mode.value===1 && e.dataIndex!=null)emit('pick',e.dataIndex)})
  resize.observe(plot.value!)
  document.addEventListener('keydown',closeZoom)
  paint()
})
onBeforeUnmount(()=>{
  resize.disconnect()
  chart?.dispose()
  document.removeEventListener('keydown',closeZoom)
})
</script>

<template>
  <section class="box curves" :class="{maximized:large}">
    <header class="curve-head">
      <h2><Icon name="chart"/>实时趋势<span class="unit">/ {{unit}}</span></h2>
      <div class="legend">
        <button v-for="s of series" :key="s.name" :aria-pressed="!hidden.includes(s.name)"
          :disabled="series.length<2" :style="{'--tone':s.color}" @click="toggleLine(s.name)">
          <i class="swatch"/>{{s.name}}
        </button>
      </div>
      <div class="curve-tabs" role="group" aria-label="图表类型">
        <button v-for="(title,i) in tabs" :key="title" :aria-pressed="mode===i" @click="selectMode(i)">{{title}}</button>
      </div>
      <button v-if="large" class="icon-button" :disabled="!samples.length" title="保存曲线 PNG" aria-label="保存曲线 PNG" @click="saveImage">
        <Icon name="save"/>
      </button>
      <button class="icon-button" :title="large?'还原图表':'放大图表'" :aria-label="large?'还原图表':'放大图表'" @click="large=!large">
        <Icon :name="large?'shrink':'expand'"/>
      </button>
    </header>
    <div class="plot-area">
      <div class="chart" ref="plot" role="img" :aria-label="tabs[mode]+'趋势图，单位'+unit"/>
      <div v-if="!samples.length" class="chart-empty">暂无数据</div>
    </div>
  </section>
</template>
