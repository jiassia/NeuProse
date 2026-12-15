import type { zh } from './zh'

export const en = {
  title: 'Draft · Read-only preview',
  close: 'Close preview',
  follow: 'Follow latest',
  pages: 'Draft slides',
  page: 'Slide {n}',
  progress: '{count} / {total} slides passed checks in this revision',
  draft: 'Not yet checked',
  refine: 'Needs refinement',
  checked: 'Checks passed',
  earlier: 'Previously checked version',
} satisfies Record<keyof typeof zh, string>
