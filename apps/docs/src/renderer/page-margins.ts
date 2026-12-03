import type { SectionSettings } from '@neuprose/docx-engine'

export type SideMargins = Pick<SectionSettings, 'marginLeft' | 'marginRight'>

export function pageMargins(
  set: SideMargins,
  pageNo: number,
  mirror: boolean,
): { left: number; right: number } {
  return mirror && pageNo % 2 === 0
    ? { left: set.marginRight, right: set.marginLeft }
    : { left: set.marginLeft, right: set.marginRight }
}

export function mirrorShiftPx(set: SideMargins, pageNo: number, mirror: boolean): number {
  return ((pageMargins(set, pageNo, mirror).left - set.marginLeft) / 1440) * 96
}
