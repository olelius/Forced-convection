<script setup lang="ts">
import { computed, nextTick, ref, watch } from 'vue'
import { version } from '../package.json'
import { formatTime, type DesktopApi, type Row, type Settings } from './desktop'
import { useInstrument } from './useInstrument'
import MeterStrip from './components/MeterStrip.vue'
import PlateDiagram from './components/PlateDiagram.vue'
import ChannelGrid from './components/ChannelGrid.vue'
import SteadyPanel from './components/SteadyPanel.vue'
import TrendChart from './components/TrendChart.vue'
import Icon from './components/Icon.vue'
import RecordTable from './components/RecordTable.vue'
import Parameters from './components/Parameters.vue'

const {status,config,port,samples,busy,failure,ready,phase,running,canRecord,run,refreshPorts,initialize} = useInstrument()
const frame = computed(()=>status.value?.frame ?? null)
const decision = computed(()=>status.value?.stability ?? null)
const locked = computed(()=>running.value || !!status.value?.seq)
const selected = ref(5)
const chart = ref<InstanceType<typeof TrendChart>>()
const rows = ref<Row[]>([])
const dialog = ref<HTMLDialogElement>()
const popup = ref<'records'|'settings'|'clear'|'remove'|'stable'|''>('')
const exiting = ref(false)
const active = computed(()=>exiting.value?'exit':popup.value)
const deleting = ref(0)
const message = ref('')
const full = ref(false)
const titles = {
  records:'数据查询',settings:'实验参数',clear:'清除数据',
  remove:'删除记录',stable:'已达到稳态',exit:'退出实验系统','':'',
}
const stateName = computed(()=>{
  if (!ready.value) return '等待桌面连接'
  if (running.value && status.value?.error) return '通信异常'
  if (running.value && !status.value?.receiving) return '正在读取'
  return {idle:'准备就绪',running:'实验进行中',paused:'已暂停',stable:'稳态暂停',
    recorded:'已采集',error:'连接失败'}[phase.value]
})
const device = computed(()=>{
  if (!ready.value) return '未连接'
  if (status.value?.error) return '通信异常'
  if (running.value) return status.value?.receiving?'设备在线':'连接中'
  if (!port.value) return '未发现串口'
  return phase.value==='idle'?'待连接':'采样暂停'
})
const alert = computed(()=>failure.value || status.value?.error ||
  (frame.value?.warnings.length ? frame.value.warnings.join('，')+'，按原规则置零' : ''))
let timer: number
function toast(text:string) {
  window.clearTimeout(timer)
  message.value=text
  timer=window.setTimeout(()=>{message.value=''},2400)
}

function selectChannel(i:number) {
  selected.value=i
  chart.value?.showTemperature()
}

function saveChart(image:string) {
  void run(async api=>{
    if (await api.save_chart(image)) toast('图片已保存')
  })
}

function toggle() {
  if (!running.value && !port.value) {
    popup.value='settings'
    return
  }
  void run(api=>running.value ? api.pause() : api.start(port.value))
}

async function query(api:DesktopApi) {
  rows.value=await api.records()
  await api.table_visible(true)
  popup.value='records'
}

function save(exitingNow=false) {
  void run(async api=>{
    if (exitingNow) {
      const done=await api.finish(true)
      if (!done) {
        exiting.value=false
        toast('已取消保存')
      }
    } else if (await api.save_records()) toast('已保存')
  })
}

function remove() {
  void run(async api=>{
    await api.delete_record(deleting.value)
    rows.value=await api.records()
    popup.value='records'
  })
}

function configure(newPort:string, cfg:Settings) {
  void run(async api=>{
    if (!config.value) return
    if (!locked.value && Object.keys(cfg).some(key=>{
      const k=key as keyof Settings
      return cfg[k]!==config.value!.settings[k]
    })) config.value.settings=await api.configure(cfg)
    if (!running.value) port.value=newPort
    popup.value=''
  })
}

function dismiss() {
  if (busy.value) return
  failure.value=''
  if (exiting.value) {
    void run(async api=>{await api.cancel_exit();exiting.value=false})
  } else if (popup.value==='remove') popup.value='records'
  else if (popup.value==='records') {
    void run(async api=>{await api.table_visible(false);popup.value=''})
  } else popup.value=''
}

let acknowledged = 0
// 仅在收到新的宿主快照时处理关闭请求；不能用旧快照把已取消的弹窗再次打开。
watch(status,next=>{if (next?.closeRequested) exiting.value=true})
watch([status,popup,exiting],()=>{
  if (!active.value && phase.value==='stable' && acknowledged!==status.value!.seq) {
    acknowledged=status.value!.seq
    popup.value='stable'
  }
})
watch(active,async value=>{
  if (value) message.value=''
  await nextTick()
  if (value && !dialog.value?.open) dialog.value?.showModal()
  if (!value) dialog.value?.close()
})
</script>

<template>
  <div class="frame">
    <header class="topbar">
      <div class="brand">
        <span class="mark">
          <svg viewBox="0 0 32 32" aria-hidden="true">
            <path d="M5 10c7 0 8-4 15-4 4 0 7 1 9 3M3 17c8 0 11-5 18-5 3 0 6 1 8 3M4 24c8 0 10-5 17-5 3 0 5 1 8 3"
              stroke="currentColor" fill="none" stroke-width="2.7" stroke-linecap="round"/>
          </svg>
        </span>
        <h1 :title="'V'+version">强迫对流换热实验系统</h1>
      </div>
      <div class="tools">
        <span class="device" :class="{online:status?.receiving,fault:!!status?.error}">
          <i class="dot"/>{{device}}
        </span>
        <button class="port" :disabled="!ready || busy" title="查看或选择串口" @click="popup='settings'">
          <Icon name="usb"/>{{port || '选择串口'}} <Icon name="more"/>
        </button>
        <span class="baud">38400 bps</span>
        <div class="toolgroup flex items-center">
          <button class="icon-button" aria-label="实验参数" title="实验参数" :disabled="busy || !ready" @click="popup='settings'"><Icon name="settings"/></button>
          <button class="icon-button" :aria-label="full?'退出全屏':'全屏显示'" :title="full?'退出全屏':'全屏显示'" :disabled="!ready || busy"
            @click="run(async api=>{await api.fullscreen();full=!full})"><Icon :name="full?'shrink':'expand'"/></button>
        </div>
      </div>
    </header>
    <main class="interface">
      <MeterStrip :frame="frame"/>
      <div class="upper">
        <PlateDiagram :selected="selected" :values="frame?.temperatures" @pick="selectChannel"/>
        <ChannelGrid :frame="frame" :selected="selected" :samples="samples" :decision="decision" @pick="selectChannel"/>
      </div>
      <div class="lower">
        <TrendChart ref="chart" :selected="selected" :samples="samples" @pick="selectChannel" @save="saveChart"/>
        <SteadyPanel :decision="decision" :cfg="config?.settings"/>
      </div>
    </main>
    <footer class="bottom">
      <div class="states">
        <span class="state" :class="{fault:!!status?.error}" aria-live="polite"><Icon :name="running?'pulse':'target'"/>{{stateName}}</span>
        <span class="sep"/>
        <span class="pair"><Icon name="clock"/>运行时间 <b>{{formatTime(status?.elapsed ?? 0)}}</b></span>
        <span class="sep"/>
        <span class="pair"><Icon name="database"/>已采集 <b>{{status?.count ?? 0}}</b> 组</span>
      </div>
      <div class="actions">
        <button class="action primary" id="toggle" :disabled="busy || !ready" @click="toggle">
          <Icon :name="running?'pause':'play'"/>{{running?'暂停':'开始'}}
        </button>
        <button class="action" id="record" :disabled="busy || !canRecord" :title="canRecord?'记录当前读数':'暂停后采集'"
          @click="run(async api=>{await api.collect();await query(api)})"><Icon name="record"/>采集</button>
        <button class="action" id="records" :disabled="busy || !ready" @click="run(query)"><Icon name="query"/>数据查询</button>
        <button class="action danger" id="clear" :disabled="busy || !ready || !status?.count" @click="popup='clear'"><Icon name="trash"/>清除数据</button>
      </div>
    </footer>
  </div>
  <div v-if="alert && !active" role="alert" class="alert">
    <Icon name="warning"/><span>{{alert}}</span>
    <button v-if="failure" @click="ready ? failure='' : initialize()">{{ready?'关闭':'重试'}}</button>
  </div>
  <div v-if="message && !active" role="status" class="toast">{{message}}</div>
  <dialog ref="dialog" :class="{wide:active==='records'}" aria-labelledby="dialog-title" @cancel.prevent="dismiss">
    <header class="dialog-head">
      <h2 id="dialog-title">{{titles[active]}}</h2>
      <button class="icon-button" aria-label="关闭" :disabled="busy" @click="dismiss"><Icon name="close"/></button>
    </header>
    <div class="dialog-body">
      <Parameters v-if="config && active==='settings'" :config="config" :port="port" :locked="locked" :running="running" :busy="busy"
        @submit="configure" @refresh="run(refreshPorts)" @cancel="dismiss"/>
      <RecordTable v-else-if="active==='records'" :headers="config?.headers ?? []" :rows="rows" :busy="busy"
        @refresh="run(async api=>{rows=await api.records()})" @save="save()" @remove="id=>{deleting=id;popup='remove'}"/>
      <template v-else-if="active==='clear' || active==='remove'">
        <p>{{active==='clear'?'清除全部 '+status?.count+' 组记录？':'删除所选记录？'}}此操作不可撤销。</p>
        <div class="dialog-actions">
          <button class="action" :disabled="busy" @click="dismiss">取消</button>
          <button class="action destructive" :disabled="busy" @click="active==='remove'?remove():run(async api=>{await api.clear_records();popup=''})">
            {{active==='remove'?'确认删除':'确认清除'}}
          </button>
        </div>
      </template>
      <template v-else-if="active==='stable'">
        <p>已自动暂停，请采集数据。</p>
        <div class="dialog-actions"><button class="action primary" @click="dismiss">确定</button></div>
      </template>
      <template v-else-if="active==='exit'">
        <p v-if="status?.count">退出将清空 {{status.count}} 组记录，是否保存？</p>
        <p v-else>确认退出？</p>
        <div class="dialog-actions">
          <button class="action" :disabled="busy" @click="dismiss">取消</button>
          <button class="action danger" :disabled="busy" @click="run(async api=>{await api.finish(false)})">{{status?.count?'不保存退出':'退出'}}</button>
          <button v-if="status?.count" class="action primary" :disabled="busy" @click="save(true)">保存并退出</button>
        </div>
      </template>
      <p v-if="failure" class="error-text" role="alert">{{failure}}</p>
      <p v-else-if="message" class="notice-text" role="status">{{message}}</p>
    </div>
  </dialog>
</template>
