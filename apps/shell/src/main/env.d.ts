declare module '*?asset' {
  const path: string
  export default path
}
declare module '*?modulePath' {
  const path: string
  export default path
}
/** Zhihu OAuth app config injected by electron.vite.config.ts (`define`); fields may be empty. */
declare const __NEUPROSE_ZHIHU_OAUTH__:
  | { appId?: string; appKey?: string; redirectUri?: string; accessSecret?: string }
  | undefined
