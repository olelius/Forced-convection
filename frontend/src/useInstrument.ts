import {computed, onBeforeUnmount, onMounted, ref, shallowRef} from 'vue'
import type {DesktopApi, Initialization, Sample, Status} from './desktop'

/** 限制在途快照为一个。实验操作使旧回包失效，防止迟到的轮询覆盖“已暂停”状态。 */
export function useInstrument() {
  const status = shallowRef<Status>()
  const config = ref<Initialization>()
  const port = ref('')
  const samples = shallowRef<Sample[]>([])
  const busy = ref(false)
  const failure = ref('')
  const ready = ref(false)
  const phase = computed(()=>status.value?.phase ?? 'idle')
  const running = computed(()=>phase.value==='running')
  const canRecord = computed(()=>!!status.value?.frame && ['paused','stable'].includes(phase.value))
  let api: DesktopApi
  let generation = 0
  let timer: number | undefined
  let stopped = false
  let connecting = false

  function showError(error:unknown) {
    failure.value = error instanceof Error ? error.message : String(error)
  }
  async function read(version:number) {
    const state = await api.snapshot(status.value?.seq ?? 0)
    if (version!==generation || stopped) return
    if (state.samples.length) {
      samples.value = samples.value.concat(state.samples).slice(-state.capacity)
    }
    status.value = state
  }
  async function poll() {
    try {
      if (!busy.value) await read(generation)
    } catch(error) {
      showError(error)
    } finally {
      if (!stopped) timer = window.setTimeout(poll, running.value ? 175 : 350)
    }
  }
  async function refreshPorts() {
    config.value = await api.initialize()
    if (!config.value.ports.some(p=>p.id===port.value)) {
      // 沿用旧版默认选取枚举到的最后一个串口，但允许在开始前纠正。
      const available = config.value.ports
      port.value = available[available.length-1]?.id ?? ''
    }
  }
  async function initialize() {
    if (connecting || ready.value || !window.pywebview?.api?.initialize) return
    connecting = true
    try {
      api = window.pywebview.api
      await refreshPorts()
      await read(generation)
      failure.value = ''
      ready.value = true
      document.documentElement.dataset.bridge='ready'
      void poll()
    } catch(error) {
      showError(error)
    } finally {
      connecting = false
    }
  }
  /** 桌面命令串行化，弹窗期间硬件线程仍按照当前实验时序工作。 */
  async function run(action:(api:DesktopApi)=>Promise<void>) {
    if (busy.value || !ready.value) return
    busy.value = true
    failure.value = ''
    const version = ++generation
    try {
      await action(api)
    } catch(error) {
      showError(error)
    } finally {
      try { await read(version) } catch(error) { showError(error) }
      busy.value = false
    }
  }
  onMounted(()=>{
    window.addEventListener('pywebviewready',initialize)
    void initialize()
  })
  onBeforeUnmount(()=>{
    stopped = true
    clearTimeout(timer)
    window.removeEventListener('pywebviewready',initialize)
  })
  return {status,config,port,samples,busy,failure,ready,phase,running,canRecord,run,refreshPorts,initialize}
}
