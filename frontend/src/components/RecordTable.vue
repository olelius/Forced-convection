<script setup lang="ts">
import { ref } from 'vue'
import Icon from './Icon.vue'
import type { Row } from '../desktop'

defineProps<{ headers: string[]; rows: Row[]; busy: boolean }>()
defineEmits<{refresh: []; save: []; remove: [id:number]}>()
const selected = ref<number>()
const menu = ref<{x:number;y:number}>()

function openMenu(e: MouseEvent,id:number) {
  selected.value=id
  // 弹窗使用原生 dialog，右键菜单仍留在同一顶层中。
  menu.value={x:Math.min(e.clientX,window.innerWidth-168),y:Math.min(e.clientY,window.innerHeight-65)}
}
</script>

<template>
  <div class="data-view" @click="menu=undefined" @keydown.esc="menu=undefined">
    <div class="table-scroll" tabindex="0" @scroll="menu=undefined">
      <table>
        <thead><tr><th scope="col">序号</th><th v-for="h of headers" :key="h" scope="col">{{h}}</th></tr></thead>
        <tbody>
          <tr v-for="(r,i) in rows" :key="r.id" :class="{selected:r.id===selected}" tabindex="0"
            :aria-selected="r.id===selected" @click="selected=r.id" @keydown.enter="selected=r.id"
            @contextmenu.prevent="openMenu($event,r.id)">
            <th scope="row">{{i+1}}</th>
            <td v-for="(cell,j) in r.cells" :key="j">{{cell}}</td>
          </tr>
        </tbody>
      </table>
      <p v-if="!rows.length" class="no-data">暂无记录</p>
    </div>
    <button v-if="menu && selected" class="context-delete" :style="{left:menu.x+'px',top:menu.y+'px'}"
      :disabled="busy" @click="$emit('remove',selected)"><Icon name="trash"/>删除此行</button>
    <div class="dialog-actions">
      <button class="action danger" :disabled="busy || !rows.some(r=>r.id===selected)"
        @click="$emit('remove',selected!)"><Icon name="trash"/>删除所选</button>
      <span class="grow aux">共 {{rows.length}} 组</span>
      <button class="action" :disabled="busy" @click="$emit('refresh')"><Icon name="refresh"/>刷新</button>
      <button class="action primary" :disabled="busy" @click="$emit('save')"><Icon name="save"/>保存</button>
    </div>
  </div>
</template>
