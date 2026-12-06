import type zh from './zh'

const labels = {
  section: "External Knowledge",
  enable: "Enable Zhihu",
  keyLink: "Get an Access Secret",
  docsLink: "Official documentation",
  testHint: "Checking quota does not consume service quota. Searches and other requests may incur charges.",
  draftTest: "Test draft secret",
  savedTest: "Test saved credential",
  sessionStorage: "Session only. Enter the secret again after restarting.",
  systemStorage: "Encrypted by the system",
  refreshQuota: "Refresh quota",
  quota: "Today's free quota",
  unknown: "Unknown",
  off: "Disabled",
  pending: "Unverified",
  connected: "Connected",
  unavailable: "Unavailable",
  restricted: "Permission denied",
  exhausted: "Quota exhausted",
  unsupported: "Unavailable in this version",
  clockHint: "Check your Access Secret and system clock.",
  search: "Zhihu search",
  answers: "Question answer excerpts",
  questions: "Questions by topic",
  webSearch: "Web search",
  hotList: "Zhihu hot list",
  creator: "My content and comments",
  zhida: "Zhihu Zhida",
  connection: "Connection",
} satisfies Record<keyof typeof zh, string>

export default labels
