import React from 'react'
import { V2RoleNodeSvg, type V2RoleNodeId } from '../v2-nodes'

export type AgentRoleKind = V2RoleNodeId

interface RolePalette {
  readonly light: string
  readonly mid: string
  readonly accent: string
  readonly washVar: string
  readonly textVar: string
  readonly label: string
}

export const ROLE_PALETTES: Record<AgentRoleKind, RolePalette> = {
  master: {
    light: '#E6EDFF',
    mid: '#BDC4F1',
    accent: '#8A9DEB',
    washVar: 'var(--as-role-master-wash)',
    textVar: 'var(--as-role-master-text)',
    label: '主控',
  },
  reading: {
    light: '#E5F4FC',
    mid: '#9FD2EE',
    accent: '#70B7DE',
    washVar: 'var(--as-role-reading-wash)',
    textVar: 'var(--as-role-reading-text)',
    label: '阅读',
  },
  data: {
    light: '#E3F6EF',
    mid: '#90D7C4',
    accent: '#57B89E',
    washVar: 'var(--as-role-data-wash)',
    textVar: 'var(--as-role-data-text)',
    label: '数据',
  },
  writing: {
    light: '#FBF1DC',
    mid: '#E4CA94',
    accent: '#CFAC69',
    washVar: 'var(--as-role-writing-wash)',
    textVar: 'var(--as-role-writing-text)',
    label: '写作',
  },
  visual: {
    light: '#F1E9FC',
    mid: '#C5AFE9',
    accent: '#A78AD8',
    washVar: 'var(--as-role-visual-wash)',
    textVar: 'var(--as-role-visual-text)',
    label: '视觉',
  },
  review: {
    light: '#FCEAE7',
    mid: '#E8B1A8',
    accent: '#D6887C',
    washVar: 'var(--as-role-review-wash)',
    textVar: 'var(--as-role-review-text)',
    label: '审查',
  },
  search: {
    light: '#EAF2F7',
    mid: '#A9C5D8',
    accent: '#7FA7C2',
    washVar: 'var(--as-role-search-wash)',
    textVar: 'var(--as-role-search-text)',
    label: '检索',
  },
}

export function inferAgentRoleKind(name?: string): AgentRoleKind {
  if (!name) return 'master'
  const lower = name.toLowerCase()
  if (/read|阅读|doc|pdf|来源/.test(lower)) return 'reading'
  if (/data|数据|sheet|calc|表|统计/.test(lower)) return 'data'
  if (/writ|写|draft|文案|润色/.test(lower)) return 'writing'
  if (/visual|视觉|slide|排版|设计|图/.test(lower)) return 'visual'
  if (/review|审|核|check|校验/.test(lower)) return 'review'
  if (/search|检|索|find|查/.test(lower)) return 'search'
  return 'master'
}

export interface RoleNodeIconProps {
  readonly role?: AgentRoleKind | undefined
  readonly size?: number | undefined
  readonly className?: string | undefined
  readonly decorative?: boolean | undefined
}

export function RoleNodeIcon({
  role = 'master',
  size = 24,
  className,
  decorative = true,
}: RoleNodeIconProps): React.JSX.Element {
  const normalizedRole: AgentRoleKind = role in ROLE_PALETTES ? role : 'master'
  const pal = ROLE_PALETTES[normalizedRole]
  return (
    <V2RoleNodeSvg
      roleId={normalizedRole}
      size={size}
      className={className}
      decorative={decorative}
      ariaLabel={decorative ? undefined : pal.label}
    />
  )
}
