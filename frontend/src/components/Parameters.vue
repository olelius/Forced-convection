<script setup lang="ts">
import { reactive, watch } from 'vue'
import type { Initialization, Settings } from '../desktop'
import Icon from './Icon.vue'

const props=defineProps<{config:Initialization; busy:boolean; running:boolean; locked:boolean; port:string}>()
const emit=defineEmits<{submit:[port:string, settings:Settings]; refresh:[]; cancel:[]}>()
const fields = [
  ['voltage','电压变化阈值','V'],['pressure','动压变化阈值','Pa'],
  ['temperature','温度稳定阈值','℃'],['timing','定时器间隔','ms'],['num','每路采样点数','点'],
] as const
const form = reactive({port:props.port,settings:{...props.config.settings}})
watch(()=>props.config.ports,ports=>{
  if (!ports.some(p=>p.id===form.port)) form.port=props.port
})
</script>

<template>
  <form @submit.prevent="emit('submit',form.port,{...form.settings})">
    <label class="field">
      <span>仪表串口</span>
      <select v-model="form.port" :disabled="running" aria-label="串口">
        <option v-if="!config.ports.length" value="">未发现串口</option>
        <option v-for="p of config.ports" :key="p.id" :value="p.id">{{p.name.includes(p.id)?p.name:p.id+' · '+p.name}}</option>
      </select>
      <button type="button" class="icon-button" aria-label="刷新串口" title="刷新串口" :disabled="busy || running"
        @click="emit('refresh')"><Icon name="refresh"/></button>
    </label>
    <p class="help">Modbus RTU · 38400 bps · 8N1 · 从站 1–4</p>
    <label v-for="[key,name,unit] of fields" :key="key" class="field">
      <span>{{name}}</span>
      <input v-model.number="form.settings[key]" :disabled="locked" type="number" required
        :step="key==='voltage'||key==='temperature'?'any':1"
        :min="key==='num'||key==='timing'?1:0" :max="key==='num'?1000000:undefined" />
      <span>{{unit}}</span>
    </label>
    <div class="dialog-actions">
      <span v-if="locked" class="grow aux">判稳参数已锁定</span>
      <button v-if="!running" type="button" class="action" @click="emit('cancel')">取消</button>
      <button type="submit" class="action primary" :disabled="busy">{{running?'关闭':'确定'}}</button>
    </div>
  </form>
</template>
