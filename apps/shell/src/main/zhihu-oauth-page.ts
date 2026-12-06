import { randomBytes } from 'node:crypto'

/**
 * The page the system browser shows after the Zhihu OAuth redirect lands on the loopback server.
 * It is a standalone document, not renderer chrome: its palette is defined once in `:root` custom
 * properties (light defaults plus a `prefers-color-scheme: dark` override) and every rule reads them.
 */
export interface CallbackPageCopy {
  ok: boolean
  zh: string
  en: string
  hintZh?: string
  hintEn?: string
}

const escape = (value: string) =>
  value.replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]!)

const CHECK = '<path d="M7.5 12.5l3 3 6-6.5" />'
const CROSS = '<path d="M9 9l6 6M15 9l-6 6" />'

export function callbackPage(copy: CallbackPageCopy): { html: string; csp: string } {
  const nonce = randomBytes(12).toString('base64')
  const hintZh = copy.hintZh ?? (copy.ok ? '此页面可以关闭。' : '请回到 NeuProse 重新登录。')
  const hintEn = copy.hintEn ?? (copy.ok ? 'You can close this tab.' : 'Return to NeuProse and sign in again.')
  const html = `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light dark">
<title>${escape(copy.zh)} · NeuProse</title>
<style>
:root {
  --page-bg: #f5f5f7;
  --page-glow: rgba(0, 113, 227, 0.10);
  --card-bg: #ffffff;
  --card-border: rgba(0, 0, 0, 0.06);
  --card-shadow: 0 1px 2px rgba(0, 0, 0, 0.04), 0 18px 48px rgba(15, 23, 42, 0.10);
  --text: #1d1d1f;
  --text-secondary: #6e6e73;
  --text-tertiary: #8e8e93;
  --ok: #1f9d55;
  --ok-soft: rgba(31, 157, 85, 0.12);
  --err: #d70015;
  --err-soft: rgba(215, 0, 21, 0.10);
  --rule: rgba(0, 0, 0, 0.08);
}
@media (prefers-color-scheme: dark) {
  :root {
    --page-bg: #161618;
    --page-glow: rgba(10, 132, 255, 0.16);
    --card-bg: #232326;
    --card-border: rgba(255, 255, 255, 0.08);
    --card-shadow: 0 1px 2px rgba(0, 0, 0, 0.3), 0 24px 56px rgba(0, 0, 0, 0.45);
    --text: #f5f5f7;
    --text-secondary: #a1a1a6;
    --text-tertiary: #8e8e93;
    --ok: #30d158;
    --ok-soft: rgba(48, 209, 88, 0.16);
    --err: #ff453a;
    --err-soft: rgba(255, 69, 58, 0.16);
    --rule: rgba(255, 255, 255, 0.10);
  }
}
* { box-sizing: border-box; }
html, body { height: 100%; margin: 0; }
body {
  display: grid;
  place-items: center;
  padding: 24px;
  background: radial-gradient(1200px 600px at 50% -10%, var(--page-glow), transparent 70%), var(--page-bg);
  color: var(--text);
  font: 15px/1.55 -apple-system, BlinkMacSystemFont, "Segoe UI Variable Text", "Segoe UI", "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", sans-serif;
  -webkit-font-smoothing: antialiased;
}
main {
  width: min(420px, 100%);
  padding: 40px 36px 32px;
  border: 1px solid var(--card-border);
  border-radius: 28px;
  background: var(--card-bg);
  box-shadow: var(--card-shadow);
  text-align: center;
  animation: enter 280ms cubic-bezier(0.2, 0.9, 0.25, 1) both;
}
.badge {
  display: inline-grid;
  place-items: center;
  width: 64px;
  height: 64px;
  margin-bottom: 20px;
  border-radius: 50%;
  background: var(--tone-soft);
  color: var(--tone);
}
.badge svg { width: 32px; height: 32px; fill: none; stroke: currentColor; stroke-width: 2.2; stroke-linecap: round; stroke-linejoin: round; }
.ok { --tone: var(--ok); --tone-soft: var(--ok-soft); }
.err { --tone: var(--err); --tone-soft: var(--err-soft); }
h1 { margin: 0; font-size: 21px; font-weight: 600; letter-spacing: -0.01em; }
.en { margin: 6px 0 0; color: var(--text-secondary); font-size: 14.5px; }
hr { width: 40px; height: 1px; margin: 24px auto 18px; border: 0; background: var(--rule); }
.hint { margin: 0; color: var(--text-tertiary); font-size: 13px; }
.hint span { display: block; }
@keyframes enter { from { opacity: 0; transform: translateY(6px) scale(0.985); } to { opacity: 1; transform: none; } }
@media (prefers-reduced-motion: reduce) {
  main { animation: fade 60ms linear both; }
  @keyframes fade { from { opacity: 0; } to { opacity: 1; } }
}
</style>
</head>
<body>
<main class="${copy.ok ? 'ok' : 'err'}" role="${copy.ok ? 'status' : 'alert'}">
  <div class="badge" aria-hidden="true"><svg viewBox="0 0 24 24">${copy.ok ? CHECK : CROSS}</svg></div>
  <h1>${escape(copy.zh)}</h1>
  <p class="en" lang="en">${escape(copy.en)}</p>
  <hr>
  <p class="hint"><span>${escape(hintZh)}</span><span lang="en">${escape(hintEn)}</span></p>
</main>
<script nonce="${nonce}">setTimeout(function () { try { window.close() } catch (e) {} }, ${copy.ok ? 1200 : 4000})</script>
</body>
</html>`
  return { html, csp: `default-src 'none'; style-src 'unsafe-inline'; script-src 'nonce-${nonce}'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'` }
}
