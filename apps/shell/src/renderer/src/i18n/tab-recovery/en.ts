import type zh from './zh'

const labels = {
  crashed: "The editor in this tab stopped unexpectedly",
  loadFailed: "This tab failed to load",
  stalled: "This tab is taking longer than usual to load",
  hint: "Reloading usually fixes this.",
  stalledHint: "You can keep waiting or reload.",
  reload: "Reload",
  close: "Close tab",
} satisfies Record<keyof typeof zh, string>

export default labels
