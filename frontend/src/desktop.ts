/** 桌面桥只传结构化数据；网页不读取串口、不保存文件、不参与判稳。 */
export interface Settings {
  voltage: number
  pressure: number
  temperature: number
  timing: number
  num: number
}

export interface Initialization {
  ports: { id: string; name: string }[]
  settings: Settings
  headers: string[]
}

export interface Frame {
  voltage: string
  current: string
  power: string
  pressure: string
  inlet: string
  room: string
  cylinder: string
  temperatures: string[]
  warnings: string[]
}

export interface Decision {
  count: number
  spans: number[]
  cylinder_delta: number
  cylinder_ok: boolean
  changed: boolean
  supply_ok: boolean
  plate_ok: boolean
  stable: boolean
}

export type Sample = [seq: number, seconds: number, temperatures: number[], power: number, pressure: number]
export type Row = { id: number; cells: string[] }
export type Phase = 'idle' | 'running' | 'paused' | 'stable' | 'recorded' | 'error'
export interface Status {
  phase: Phase
  receiving: boolean
  seq: number
  port: string
  elapsed: number
  error: string
  frame: Frame | null
  stability: Decision | null
  count: number
  closeRequested: boolean
  samples: Sample[]
  capacity: number
}

export interface DesktopApi {
  initialize(): Promise<Initialization>
  snapshot(after: number): Promise<Status>
  configure(cfg: Settings): Promise<Settings>
  start(port: string): Promise<void>
  pause(): Promise<void>
  collect(): Promise<void>
  table_visible(open: boolean): Promise<void>
  records(): Promise<Row[]>
  delete_record(id: number): Promise<void>
  clear_records(): Promise<void>
  save_records(): Promise<boolean>
  save_chart(image: string): Promise<boolean>
  cancel_exit(): Promise<void>
  finish(save: boolean): Promise<boolean>
  fullscreen(): Promise<void>
}

declare global {
  interface Window {
    pywebview?: { api: DesktopApi }
  }
}

export const channelName = (index: number) => 'CH' + String(index + 1).padStart(2, '0')

/** 曲线与时间栏使用同一条实际运行时间轴；暂停期间时间不增长。 */
export function formatTime(seconds: number, short = false) {
  const h = Math.floor(seconds / 3600)
  const parts = [h, Math.floor(seconds / 60) % 60, Math.floor(seconds % 60)]
  return parts.slice(short && !h ? 1 : 0).map(n => n.toString().padStart(2, '0')).join(':')
}
