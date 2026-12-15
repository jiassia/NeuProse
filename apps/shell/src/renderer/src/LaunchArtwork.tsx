import { useId } from 'react'

export function LaunchArtwork() {
  const id = useId()
  const ink = (name: string) => `url(#${id}-${name})`
  return (
    <svg className="launch-art" viewBox="-330 0 1020 250" preserveAspectRatio="none" aria-hidden="true">
      <defs>
        <linearGradient id={`${id}-blue`} x1="0" y1="1" x2=".88" y2=".25">
          <stop stopColor="var(--as-mod-workspace-wash)" />
          <stop offset=".35" stopColor="var(--as-accent)" stopOpacity=".5" />
          <stop offset=".72" stopColor="var(--as-action)" />
          <stop offset="1" stopColor="var(--as-accent)" />
        </linearGradient>
        <linearGradient id={`${id}-aqua`} x1=".16" y1=".9" x2=".92" y2=".1">
          <stop stopColor="var(--as-accent)" stopOpacity=".12" />
          <stop offset=".54" stopColor="var(--as-role-reading-accent)" />
          <stop offset=".78" stopColor="var(--as-on-action)" stopOpacity=".86" />
          <stop offset="1" stopColor="var(--as-role-data-accent)" />
        </linearGradient>
        <linearGradient id={`${id}-coral`} x1="0" y1=".8" x2="1" y2=".2">
          <stop stopColor="var(--as-mod-markdown)" stopOpacity=".12" />
          <stop offset=".48" stopColor="var(--as-role-visual-accent)" />
          <stop offset=".78" stopColor="var(--as-role-review-accent)" />
          <stop offset="1" stopColor="var(--as-mod-slides-wash)" />
        </linearGradient>
        <linearGradient id={`${id}-glint`} x1=".25" y1="0" x2=".75" y2="1">
          <stop stopColor="var(--as-on-action)" stopOpacity=".06" />
          <stop offset=".5" stopColor="var(--as-on-action)" stopOpacity=".68" />
          <stop offset="1" stopColor="var(--as-on-action)" stopOpacity="0" />
        </linearGradient>
      </defs>
      <path fill={ink('coral')} d="M165 270C355 122 500 328 743 18V270Z" />
      <path fill={ink('blue')} d="M-20 248C305 276 261 -30 559 -30H730V22C518 -11 542 260 198 266Z" />
      <path fill={ink('glint')} d="M21 251C363 259 215 -42 696 -14C383 2 439 264 21 251Z" />
      <path fill={ink('aqua')} d="M-45 278C205 156 325 284 439 78C530 -84 582 45 739 -61C494 27 610 279 260 269Z" />
      <path fill={ink('blue')} d="M92 263C450 269 387 186 537 88C617 36 658 75 738 -26C644 156 506 251 370 268Z" />
      <path fill={ink('glint')} d="M240 268C485 251 403 156 608 65C592 207 478 257 240 268Z" />
      <path fill={ink('coral')} d="M344 268C590 233 549 123 721 80V268Z" />
      <path fill={ink('glint')} d="M407 265C572 227 619 111 730 90V135C629 135 570 244 407 265Z" />
      <path fill="none" stroke={ink('glint')} strokeWidth="1.5"
        d="M68 238C312 174 340 269 448 73S607 112 735 -70M125 256C446 271 398 168 537 88C617 36 658 75 738 -26M344 268C590 233 549 123 721 80" />
    </svg>
  )
}
