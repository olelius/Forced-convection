<script setup lang="ts">
defineProps<{ name: string }>()

// 图标均为本地路径常量，不从桥接或网络加载 HTML。
const paths: Record<string, string> = {
  pause: '<path stroke-width="4" d="M8 5v14m8-14v14"/>',
  play: '<path d="M6 4.4a.9.9 0 0 1 1.4-.8l12 7.7a.85.85 0 0 1 0 1.4l-12 7.7a.9.9 0 0 1-1.4-.8Z" fill="currentColor"/>',
  record: '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="4" fill="currentColor" stroke="none"/>',
  trash: '<path d="M3 6h18M9 6V3h6v3M5.5 6l1 14a1 1 0 0 0 1 1h9a1 1 0 0 0 1-1l1-14M10 10v7m4-7v7"/>',
  query: '<path d="M19 9V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2h5M3 8h16M8 8v12M3 14h6"/><circle cx="16" cy="15.5" r="4"/><path d="m19 18.5 3 3"/>',
  clock: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
  database: '<ellipse cx="12" cy="5.5" rx="8" ry="3.5"/><path d="M4 5.5v13c0 4.7 16 4.7 16 0v-13M4 12c0 4.7 16 4.7 16 0"/>',
  settings: '<path d="M4 7h8m4 0h4M4 17h4m4 0h8"/><circle cx="14" cy="7" r="2.5"/><circle cx="10" cy="17" r="2.5"/>',
  expand: '<path d="M4 9V4h5m6 0h5v5M4 15v5h5m6 0h5v-5"/>',
  shrink: '<path d="M9 4v5H4m16 0h-5V4m0 16v-5h5M4 15h5v5"/>',
  close: '<path d="m6 6 12 12M6 18 18 6"/>',
  usb: '<path d="M3 12h15m-4-4 5 4-5 4M7 12l3-6h3M8 12l3 6h3"/><circle cx="3" cy="12" r="1.2"/><rect x="13" y="4.5" width="3" height="3" rx=".4"/><circle cx="15" cy="18" r="1.4"/>',
  pulse: '<path d="M2 12h5l3-8 4 16 3-8h5"/>',
  voltage: '<path d="M13 2 4 14h7l-1 8 10-13h-8l1-7Z"/>',
  current: '<path d="M2 12c2.2 0 2.5-6 5-6 4.6 0 5.5 12 10 12 2.7 0 3-6 5-6"/>',
  power: '<path d="M4 19a10 10 0 1 1 16 0H4ZM6 13H4m4-5-1-1m5 0V5m6 8h2m-8 2 5-6"/><circle cx="12" cy="15" r="1.3"/>',
  pressure: '<path d="M3 8h10a3 3 0 1 0-3-3M2 12h17a2.6 2.6 0 1 0-2.6-2.6M4 16h9a2.8 2.8 0 1 1-2.8 2.8"/>',
  inlet: '<path d="M5 14V5a3 3 0 0 1 6 0v9a4.8 4.8 0 1 1-6 0M8 9v9m7-9h7m-3-3 3 3-3 3"/><circle cx="8" cy="17.5" r="1.3"/>',
  room: '<path d="M3 11 12 3l9 8M6 9v11h12V9M9 15h6"/>',
  cylinder: '<ellipse cx="12" cy="5" rx="7" ry="3"/><path d="M5 5v14c0 4 14 4 14 0V5M8 12v5"/>',
  grid: '<rect x="3" y="3" width="7" height="7" rx="1.5"/><rect x="14" y="3" width="7" height="7" rx="1.5"/><rect x="3" y="14" width="7" height="7" rx="1.5"/><rect x="14" y="14" width="7" height="7" rx="1.5"/>',
  plate: '<path d="m2 8 10-5 10 5-10 5L2 8Zm0 4 10 5 10-5M2 16l10 5 10-5"/>',
  target: '<circle cx="12" cy="12" r="8"/><path d="M12 2v4m0 12v4M2 12h4m12 0h4"/><circle cx="12" cy="12" r="2.5"/>',
  chart: '<path d="M3 4v16h18M6.5 14l4.5-5 4 3 6-7"/>',
  info: '<circle cx="12" cy="12" r="9"/><path d="M12 11v5"/><circle fill="currentColor" stroke="none" cx="12" cy="7.5" r="1.2"/>',
  check: '<path d="m5 12 4.5 4.5L19 7"/>',
  arrow: '<path d="M3 12h17m-6-6 6 6-6 6"/>',
  thermo: '<path d="M8 13V5a3.2 3.2 0 0 1 6.4 0v8a5 5 0 1 1-6.4 0ZM11.2 9v8M18 6h3m-3 4h2"/><circle cx="11.2" cy="17" r="1.4"/>',
  refresh: '<path d="M21 4v6h-6M3 20v-6h6M4.4 9a8 8 0 0 1 14-3L21 10M3 14l2.6 4a8 8 0 0 0 14-3"/>',
  save: '<path d="M12 3v12m-5-5 5 5 5-5M4 15v5h16v-5"/>',
  warning: '<path d="M11 4a1.2 1.2 0 0 1 2 0l9 16H2zM12 9v4m0 3v.3"/>',
  more: '<path d="m6 9 6 6 6-6"/>',
}
</script>

<template>
  <svg class="ic" aria-hidden="true" viewBox="0 0 24 24" v-html="paths[name]" />
</template>
