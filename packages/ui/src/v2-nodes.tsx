import React, { memo, useId } from 'react'

export type V2RoleNodeId = "master" | "reading" | "data" | "writing" | "visual" | "review" | "search"
export type V2ModuleNodeId = "docs" | "sheets" | "slides" | "pdf" | "markdown"

export interface V2NodeSvgProps extends Omit<React.SVGProps<SVGSVGElement>, 'width' | 'height'> {

  size?: number | undefined

  ariaLabel?: string | undefined

  decorative?: boolean | undefined
}

export interface V2RoleNodeSvgProps extends V2NodeSvgProps {
  roleId: V2RoleNodeId
}

export interface V2ModuleNodeSvgProps extends V2NodeSvgProps {
  moduleId: V2ModuleNodeId
}

export const V2RoleNodeSvg = memo(function V2RoleNodeSvg({
  roleId,
  size = 24,
  ariaLabel,
  decorative = false,
  className,
  style,
  ...svgProps
}: V2RoleNodeSvgProps): React.JSX.Element {
  const rawId = useId()
  const uid = `as_role_${rawId.replace(/[^a-zA-Z0-9_]/g, '_')}`
  const mergedClassName = className ? `as-v2-role-node-svg ${className}` : 'as-v2-role-node-svg'

  switch (roleId) {
    case "master":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "主控代理")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <radialGradient id={`${uid}_orb`} cx="35%" cy="25%" r="80%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="1" />
              <stop offset="28%" stopColor="#E6EDFF" stopOpacity="0.95" />
              <stop offset="62%" stopColor="#BDC4F1" stopOpacity="0.94" />
              <stop offset="83%" stopColor="#B8E5FC" stopOpacity="0.82" />
              <stop offset="100%" stopColor="#D7DBFF" stopOpacity="1" />
            </radialGradient>
            <linearGradient id={`${uid}_thread`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#D7DCFF" stopOpacity="0.9" />
              <stop offset="48%" stopColor="#BBC7F4" stopOpacity="1" />
              <stop offset="100%" stopColor="#EFF5FF" stopOpacity="1" />
            </linearGradient>
          </defs>
          <path d="M256 213C256 300 97 221 97 331M256 213v118M256 213c0 87 159 8 159 118" fill="none" stroke={`url(#${uid}_thread)`} strokeWidth="22" strokeLinecap="round" strokeLinejoin="round" filter={`url(#${uid}_shadow)`} />
          <path d="M251 213C251 292 92 219 92 330M251 213v117M251 213c0 88 159 8 159 117" fill="none" stroke="#FFFFFF" strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" opacity=".75" />
          <circle cx="256" cy="143" r="91" fill={`url(#${uid}_orb)`} stroke="#CFD8FF" strokeWidth="2" filter={`url(#${uid}_shadow)`} />
          <circle cx="256" cy="143" r="89" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" />
          <path d="M192.3 126.62C196.85 65.65 246.9 53.82000000000001 276.93 72.02" fill="none" stroke="#FFFFFF" strokeWidth="10.92" strokeLinecap="round" strokeLinejoin="round" opacity=".72" />
          <path d="M225.06 208.51999999999998Q286.94 228.54 316.06 165.75" fill="none" stroke="#D5F9FF" strokeWidth="7.28" strokeLinecap="round" strokeLinejoin="round" opacity=".8" />
          <circle cx="97" cy="367" r="65" fill={`url(#${uid}_orb)`} stroke="#CFD8FF" strokeWidth="2" filter={`url(#${uid}_shadow)`} />
          <circle cx="97" cy="367" r="63" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" />
          <path d="M51.5 355.3C54.75 311.75 90.5 303.3 111.95 316.3" fill="none" stroke="#FFFFFF" strokeWidth="7.8" strokeLinecap="round" strokeLinejoin="round" opacity=".72" />
          <path d="M74.9 413.8Q119.1 428.1 139.9 383.25" fill="none" stroke="#D5F9FF" strokeWidth="5.2" strokeLinecap="round" strokeLinejoin="round" opacity=".8" />
          <circle cx="256" cy="367" r="65" fill={`url(#${uid}_orb)`} stroke="#CFD8FF" strokeWidth="2" filter={`url(#${uid}_shadow)`} />
          <circle cx="256" cy="367" r="63" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" />
          <path d="M210.5 355.3C213.75 311.75 249.5 303.3 270.95 316.3" fill="none" stroke="#FFFFFF" strokeWidth="7.8" strokeLinecap="round" strokeLinejoin="round" opacity=".72" />
          <path d="M233.9 413.8Q278.1 428.1 298.9 383.25" fill="none" stroke="#D5F9FF" strokeWidth="5.2" strokeLinecap="round" strokeLinejoin="round" opacity=".8" />
          <circle cx="415" cy="367" r="65" fill={`url(#${uid}_orb)`} stroke="#CFD8FF" strokeWidth="2" filter={`url(#${uid}_shadow)`} />
          <circle cx="415" cy="367" r="63" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" />
          <path d="M369.5 355.3C372.75 311.75 408.5 303.3 429.95 316.3" fill="none" stroke="#FFFFFF" strokeWidth="7.8" strokeLinecap="round" strokeLinejoin="round" opacity=".72" />
          <path d="M392.9 413.8Q437.1 428.1 457.9 383.25" fill="none" stroke="#D5F9FF" strokeWidth="5.2" strokeLinecap="round" strokeLinejoin="round" opacity=".8" />
        </svg>
      )
    case "reading":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "阅读代理")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_blueCover`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#C5ECFF" stopOpacity="1" />
              <stop offset="42%" stopColor="#82CEFA" stopOpacity="0.95" />
              <stop offset="100%" stopColor="#AAD8FF" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_leftPage`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.94" />
              <stop offset="50%" stopColor="#D2ECFD" stopOpacity="0.92" />
              <stop offset="100%" stopColor="#91C9EF" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_rightPage`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#A2D3F2" stopOpacity="1" />
              <stop offset="58%" stopColor="#E8F6FF" stopOpacity="0.92" />
              <stop offset="100%" stopColor="#BDDCF7" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_diamond`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#E8FAFF" stopOpacity="1" />
              <stop offset="45%" stopColor="#94D5FF" stopOpacity="1" />
              <stop offset="72%" stopColor="#5DBAFB" stopOpacity="1" />
              <stop offset="100%" stopColor="#C4EAFF" stopOpacity="1" />
            </linearGradient>
          </defs>
          <rect x="72" y="192" width="368" height="207" rx="23" fill={`url(#${uid}_blueCover)`} stroke="#9CD8FF" strokeWidth="2" filter={`url(#${uid}_shadow)`} />
          <path d="M98 159c69-7 132 10 158 51 30-38 87-58 158-51v209c-63-8-118 5-158 38-40-33-95-46-158-38Z" fill={`url(#${uid}_leftPage)`} stroke="#C7E9FF" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M256 210c30-38 87-58 158-51v209c-63-8-118 5-158 38Z" fill={`url(#${uid}_rightPage)`} stroke="none" strokeWidth="1" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M100 162c67-5 123 12 151 50v182c-35-28-90-40-149-34Z" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M261 211c35-35 86-53 148-48v197c-62-6-110 7-148 33Z" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M256 215v180" fill="none" stroke="#80BCE6" strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" opacity=".7" />
          <path d="m338 87 30 37-30 38-31-38Z" fill={`url(#${uid}_diamond)`} stroke="#9AD7FF" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
          <path d="m338 90-10 33 10 34 27-33Z" fill="#EFFAFF" stroke="none" strokeWidth="1" strokeLinecap="round" strokeLinejoin="round" opacity=".4" />
        </svg>
      )
    case "data":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "数据代理")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_mint`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#F5FFFB" stopOpacity="1" />
              <stop offset="30%" stopColor="#A3E8D2" stopOpacity="0.96" />
              <stop offset="65%" stopColor="#3BB59C" stopOpacity="1" />
              <stop offset="100%" stopColor="#94E4CF" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_mintSide`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#81D6C0" stopOpacity="1" />
              <stop offset="100%" stopColor="#2CA38B" stopOpacity="1" />
            </linearGradient>
          </defs>
          <rect x="92" y="284" width="100" height="142" rx="19" fill={`url(#${uid}_mint)`} stroke="#72C9B5" strokeWidth="2" filter={`url(#${uid}_shadow)`} />
          <rect x="98" y="289" width="88" height="132" rx="15" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" />
          <path d="M175 293V418" fill="none" stroke="#268F7C" strokeWidth="8" strokeLinecap="round" strokeLinejoin="round" opacity=".24" />
          <path d="M105 302Q131 291 174 296" fill="none" stroke="#FFFFFF" strokeWidth="9" strokeLinecap="round" strokeLinejoin="round" opacity=".7" />
          <rect x="202" y="197" width="100" height="229" rx="19" fill={`url(#${uid}_mint)`} stroke="#72C9B5" strokeWidth="2" filter={`url(#${uid}_shadow)`} />
          <rect x="208" y="202" width="88" height="219" rx="15" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" />
          <path d="M285 206V418" fill="none" stroke="#268F7C" strokeWidth="8" strokeLinecap="round" strokeLinejoin="round" opacity=".24" />
          <path d="M215 215Q241 204 284 209" fill="none" stroke="#FFFFFF" strokeWidth="9" strokeLinecap="round" strokeLinejoin="round" opacity=".7" />
          <rect x="312" y="100" width="100" height="326" rx="19" fill={`url(#${uid}_mint)`} stroke="#72C9B5" strokeWidth="2" filter={`url(#${uid}_shadow)`} />
          <rect x="318" y="105" width="88" height="316" rx="15" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" />
          <path d="M395 109V418" fill="none" stroke="#268F7C" strokeWidth="8" strokeLinecap="round" strokeLinejoin="round" opacity=".24" />
          <path d="M325 118Q351 107 394 112" fill="none" stroke="#FFFFFF" strokeWidth="9" strokeLinecap="round" strokeLinejoin="round" opacity=".7" />
          <rect x="110" y="324" width="16" height="17" rx="4" fill="#DBF9EF" stroke="#B5ECDD" strokeWidth="1" />
          <rect x="134" y="324" width="16" height="17" rx="4" fill="#DBF9EF" stroke="#B5ECDD" strokeWidth="1" />
          <rect x="158" y="324" width="16" height="17" rx="4" fill="#DBF9EF" stroke="#B5ECDD" strokeWidth="1" />
          <rect x="110" y="348" width="16" height="17" rx="4" fill="#DBF9EF" stroke="#B5ECDD" strokeWidth="1" />
          <rect x="134" y="348" width="16" height="17" rx="4" fill="#DBF9EF" stroke="#B5ECDD" strokeWidth="1" />
          <rect x="158" y="348" width="16" height="17" rx="4" fill="#DBF9EF" stroke="#B5ECDD" strokeWidth="1" />
          <rect x="110" y="372" width="16" height="17" rx="4" fill="#DBF9EF" stroke="#B5ECDD" strokeWidth="1" />
          <rect x="134" y="372" width="16" height="17" rx="4" fill="#DBF9EF" stroke="#B5ECDD" strokeWidth="1" />
          <rect x="158" y="372" width="16" height="17" rx="4" fill="#DBF9EF" stroke="#B5ECDD" strokeWidth="1" />
          <rect x="80" y="422" width="344" height="17" rx="8" fill={`url(#${uid}_mint)`} stroke="#6FC9B5" strokeWidth="2" />
          <path d="M91 428h320" fill="none" stroke="#EEFFF7" strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" opacity=".75" />
        </svg>
      )
    case "writing":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "写作代理")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_ribbon`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#F2CE9B" stopOpacity="1" />
              <stop offset="24%" stopColor="#FFF9EE" stopOpacity="1" />
              <stop offset="53%" stopColor="#F3D7B4" stopOpacity="1" />
              <stop offset="83%" stopColor="#FFEFDB" stopOpacity="1" />
              <stop offset="100%" stopColor="#D7A66D" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_gold`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFF7D7" stopOpacity="1" />
              <stop offset="23%" stopColor="#E5B16A" stopOpacity="1" />
              <stop offset="49%" stopColor="#FFE1A4" stopOpacity="1" />
              <stop offset="72%" stopColor="#E8A443" stopOpacity="1" />
              <stop offset="100%" stopColor="#FFF2CC" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_nib`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFEDB7" stopOpacity="1" />
              <stop offset="33%" stopColor="#FFD17C" stopOpacity="1" />
              <stop offset="72%" stopColor="#E8A34B" stopOpacity="1" />
              <stop offset="100%" stopColor="#FFF2CC" stopOpacity="1" />
            </linearGradient>
          </defs>
          <path d="M74 171c12-38 62-48 98-26-47 60 19 76 92 64 116-20 184 15 184 81v80c-17-74-104-59-189-46-115 18-185-5-185-66Z" fill={`url(#${uid}_ribbon)`} stroke="#E7BF91" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" filter={`url(#${uid}_shadow)`} />
          <path d="M77 177c-8 59 65 73 187 54 84-13 140 6 169 43M84 174v74c0 56 68 67 154 54" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M448 370c-6 41-55 64-96 52 35-19 38-50 21-82 38-3 65 9 75 30Z" fill={`url(#${uid}_ribbon)`} stroke="#E7BF91" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
          <g transform="rotate(35 256 256)" filter={`url(#${uid}_shadow)`}>
            <rect x="218" y="33" width="86" height="181" rx="33" fill={`url(#${uid}_gold)`} stroke="#DCA15D" strokeWidth="2" />
            <path d="M228 49c12-11 49-14 64 0M224 184h74" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" />
            <rect x="214" y="195" width="94" height="24" rx="10" fill={`url(#${uid}_gold)`} stroke="#D49B52" strokeWidth="2" />
            <path d="M221 220h80l-5 103-35 104-35-104Z" fill={`url(#${uid}_nib)`} stroke="#D59B51" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
            <path d="M230 226h62l-3 94-28 96-28-96Z" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" />
            <circle cx="261" cy="280" r="13" fill="#CB8532" stroke="#FBE4B3" strokeWidth="2" />
            <path d="M261 293v125" fill="none" stroke="#BA782C" strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" />
          </g>
        </svg>
      )
    case "visual":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "视觉代理")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_violet`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#F5EFFF" stopOpacity="1" />
              <stop offset="29%" stopColor="#CEB7F6" stopOpacity="1" />
              <stop offset="64%" stopColor="#A180E6" stopOpacity="1" />
              <stop offset="100%" stopColor="#D4C2F8" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_violetFront`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#EEE6FF" stopOpacity="1" />
              <stop offset="39%" stopColor="#C5A7F4" stopOpacity="1" />
              <stop offset="75%" stopColor="#AA88E8" stopOpacity="1" />
              <stop offset="100%" stopColor="#D9C7FC" stopOpacity="1" />
            </linearGradient>
            <radialGradient id={`${uid}_pivot`} cx="35%" cy="25%" r="80%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="1" />
              <stop offset="38%" stopColor="#E0C5F8" stopOpacity="1" />
              <stop offset="68%" stopColor="#B299EC" stopOpacity="1" />
              <stop offset="100%" stopColor="#BFEAFE" stopOpacity="1" />
            </radialGradient>
          </defs>
          <g filter={`url(#${uid}_shadow)`}>
            <g transform="rotate(0 135 403)">
              <rect x="98" y="84" width="173" height="334" rx="49" fill={`url(#${uid}_violet)`} stroke="#CEBAF3" strokeWidth="2" />
              <path d="M109 131c0-26 15-38 34-38h82c19 0 33 12 33 33" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" />
              <path d="M110 140v235c0 19 13 31 26 31" fill="none" stroke="#F4EFFF" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" opacity=".5" />
            </g>
            <g transform="rotate(30 135 403)">
              <rect x="98" y="84" width="173" height="334" rx="49" fill={`url(#${uid}_violet)`} stroke="#CEBAF3" strokeWidth="2" />
              <path d="M109 131c0-26 15-38 34-38h82c19 0 33 12 33 33" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" />
              <path d="M110 140v235c0 19 13 31 26 31" fill="none" stroke="#F4EFFF" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" opacity=".5" />
            </g>
            <g transform="rotate(58 135 403)">
              <rect x="98" y="84" width="173" height="334" rx="49" fill={`url(#${uid}_violetFront)`} stroke="#CEBAF3" strokeWidth="2" />
              <path d="M109 131c0-26 15-38 34-38h82c19 0 33 12 33 33" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" />
              <path d="M110 140v235c0 19 13 31 26 31" fill="none" stroke="#F4EFFF" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" opacity=".5" />
            </g>
            <circle cx="135" cy="403" r="34" fill={`url(#${uid}_pivot)`} stroke="#D4BEF5" strokeWidth="2" />
            <circle cx="135" cy="403" r="31" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="3" />
          </g>
        </svg>
      )
    case "review":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "审查代理")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_coral`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFF2EB" stopOpacity="1" />
              <stop offset="25%" stopColor="#F4B7A8" stopOpacity="1" />
              <stop offset="56%" stopColor="#EF8B78" stopOpacity="1" />
              <stop offset="100%" stopColor="#F6C8BC" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_coralEdge`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFF4EB" stopOpacity="1" />
              <stop offset="40%" stopColor="#EFB09F" stopOpacity="1" />
              <stop offset="100%" stopColor="#F8D5CA" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_checkGlass`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="1" />
              <stop offset="45%" stopColor="#FFF0E7" stopOpacity="1" />
              <stop offset="100%" stopColor="#F6D2C6" stopOpacity="1" />
            </linearGradient>
          </defs>
          <path d="M256 70c59 49 124 47 163 69 17 10 20 26 20 58v84c0 92-80 151-183 193C153 432 73 373 73 281v-84c0-32 3-48 20-58 39-22 104-20 163-69Z" fill={`url(#${uid}_coral)`} stroke="#F1B09F" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" filter={`url(#${uid}_shadow)`} />
          <path d="M256 84c62 48 123 48 158 65 14 8 16 21 16 48v84c0 82-74 140-174 182-100-42-174-100-174-182v-84c0-27 2-40 16-48 35-17 96-17 158-65Z" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="6" strokeLinecap="round" strokeLinejoin="round" />
          <path d="m157 265 72 76 129-137" fill="none" stroke="#DA7B66" strokeWidth="57" strokeLinecap="round" strokeLinejoin="round" opacity=".24" />
          <path d="m157 255 72 76 129-137" fill="none" stroke={`url(#${uid}_checkGlass)`} strokeWidth="51" strokeLinecap="round" strokeLinejoin="round" />
          <path d="m156 242 73 77 127-137" fill="none" stroke="#FFFFFF" strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" opacity=".72" />
        </svg>
      )
    case "search":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "检索代理")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_lens`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#F7FBFF" stopOpacity="1" />
              <stop offset="26%" stopColor="#B6D6EC" stopOpacity="1" />
              <stop offset="49%" stopColor="#88B5D2" stopOpacity="1" />
              <stop offset="73%" stopColor="#E2F2FD" stopOpacity="1" />
              <stop offset="100%" stopColor="#97BAD4" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_searchPage`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#F6FBFF" stopOpacity="1" />
              <stop offset="55%" stopColor="#D6E8F4" stopOpacity="1" />
              <stop offset="100%" stopColor="#B8D5E8" stopOpacity="1" />
            </linearGradient>
          </defs>
          <path d="m355 351 89 89" fill="none" stroke="#87B0CA" strokeWidth="64" strokeLinecap="round" strokeLinejoin="round" filter={`url(#${uid}_shadow)`} />
          <path d="m354 347 89 89" fill="none" stroke={`url(#${uid}_lens)`} strokeWidth="55" strokeLinecap="round" strokeLinejoin="round" />
          <path d="m362 341 79 79" fill="none" stroke="#EDF9FF" strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" opacity=".7" />
          <circle cx="227" cy="224" r="151" fill="none" stroke={`url(#${uid}_lens)`} strokeWidth="48" filter={`url(#${uid}_shadow)`} />
          <circle cx="227" cy="224" r="173" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="4" />
          <circle cx="227" cy="224" r="127" fill="#EEF8FD" stroke="#C5E0EF" strokeWidth="3" fillOpacity=".18" />
          <path d="M181 143h82l35 35v112c0 15-10 24-25 24h-92c-15 0-24-9-24-24V167c0-15 9-24 24-24Z" fill={`url(#${uid}_searchPage)`} stroke="#C2DBEC" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M263 143v35h35" fill="none" stroke="#EFF8FF" strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M189 201h39M189 235h80M189 269h80" fill="none" stroke="#8FB4CD" strokeWidth="14" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M105 153c28-53 75-82 137-81" fill="none" stroke="#FFFFFF" strokeWidth="7" strokeLinecap="round" strokeLinejoin="round" opacity=".8" />
        </svg>
      )
  }
})

export const V2ModuleNodeSvg = memo(function V2ModuleNodeSvg({
  moduleId,
  size = 44,
  ariaLabel,
  decorative = false,
  className,
  style,
  ...svgProps
}: V2ModuleNodeSvgProps): React.JSX.Element {
  const rawId = useId()
  const uid = `as_mod_${rawId.replace(/[^a-zA-Z0-9_]/g, '_')}`
  const mergedClassName = className ? `as-v2-mod-node-svg ${className}` : 'as-v2-mod-node-svg'

  switch (moduleId) {
    case "docs":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "Word 文档")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_documentBlue`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#D7F1FF" stopOpacity="1" />
              <stop offset="28%" stopColor="#A0D5FF" stopOpacity="1" />
              <stop offset="62%" stopColor="#65ACF0" stopOpacity="1" />
              <stop offset="100%" stopColor="#A7D5FF" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_foldBlue`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#A9D8FF" stopOpacity="1" />
              <stop offset="45%" stopColor="#E9F7FF" stopOpacity="1" />
              <stop offset="100%" stopColor="#BBDFFB" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_letterWhite`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="100%" stopColor="#DCEFFF" stopOpacity="0.93" />
            </linearGradient>
          </defs>
          <path d="M151 75h149l101 101v223c0 31-20 51-51 51H151c-31 0-51-20-51-51V126c0-31 20-51 51-51Z" fill={`url(#${uid}_documentBlue)`} stroke="#91C5F6" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" filter={`url(#${uid}_shadow)`} />
          <path d="M151 82h146l97 97v218c0 29-18 46-46 46H153c-29 0-46-17-46-46V128c0-29 17-46 44-46Z" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M300 75v70c0 20 11 31 31 31h70Z" fill={`url(#${uid}_foldBlue)`} stroke="#BADCF7" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M301 79v64c0 20 12 30 30 30h63" fill="none" stroke="#EDF8FF" strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M156 226h105M156 283h180M156 340h180" fill="none" stroke={`url(#${uid}_letterWhite)`} strokeWidth="23" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      )
    case "sheets":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "Excel 表格")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_sheetGreen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#D9FFF0" stopOpacity="1" />
              <stop offset="24%" stopColor="#8ED9BB" stopOpacity="1" />
              <stop offset="53%" stopColor="#4BAA82" stopOpacity="1" />
              <stop offset="100%" stopColor="#B8EFDB" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_headerGreen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#44AF7E" stopOpacity="1" />
              <stop offset="100%" stopColor="#1B8754" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_cellGreen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#C3F2DF" stopOpacity="0.7" />
              <stop offset="100%" stopColor="#83CDB2" stopOpacity="0.85" />
            </linearGradient>
            <radialGradient id={`${uid}_cellGlow`} cx="35%" cy="25%" r="80%">
              <stop offset="0%" stopColor="#EEFFF5" stopOpacity="1" />
              <stop offset="55%" stopColor="#BFFBDD" stopOpacity="1" />
              <stop offset="100%" stopColor="#8EDBB9" stopOpacity="1" />
            </radialGradient>
          </defs>
          <rect x="90" y="90" width="332" height="332" rx="67" fill={`url(#${uid}_sheetGreen)`} stroke="#72BFA1" strokeWidth="2.5" filter={`url(#${uid}_shadow)`} />
          <rect x="98" y="98" width="316" height="316" rx="61" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" />
          <rect x="113" y="128" width="88" height="57" rx="7" fill={`url(#${uid}_headerGreen)`} stroke="#74C59F" strokeWidth="1.8" />
          <rect x="209" y="128" width="88" height="57" rx="7" fill={`url(#${uid}_headerGreen)`} stroke="#74C59F" strokeWidth="1.8" />
          <rect x="305" y="128" width="88" height="57" rx="7" fill={`url(#${uid}_headerGreen)`} stroke="#74C59F" strokeWidth="1.8" />
          <rect x="113" y="194" width="88" height="57" rx="7" fill={`url(#${uid}_cellGreen)`} stroke="#CCF4E2" strokeWidth="1.8" />
          <rect x="209" y="194" width="88" height="57" rx="7" fill={`url(#${uid}_cellGlow)`} stroke="#CCF4E2" strokeWidth="1.8" />
          <rect x="305" y="194" width="88" height="57" rx="7" fill={`url(#${uid}_cellGreen)`} stroke="#CCF4E2" strokeWidth="1.8" />
          <rect x="113" y="260" width="88" height="57" rx="7" fill={`url(#${uid}_cellGreen)`} stroke="#CCF4E2" strokeWidth="1.8" />
          <rect x="209" y="260" width="88" height="57" rx="7" fill={`url(#${uid}_cellGreen)`} stroke="#CCF4E2" strokeWidth="1.8" />
          <rect x="305" y="260" width="88" height="57" rx="7" fill={`url(#${uid}_cellGreen)`} stroke="#CCF4E2" strokeWidth="1.8" />
          <rect x="113" y="326" width="88" height="57" rx="7" fill={`url(#${uid}_cellGreen)`} stroke="#CCF4E2" strokeWidth="1.8" />
          <rect x="209" y="326" width="88" height="57" rx="7" fill={`url(#${uid}_cellGreen)`} stroke="#CCF4E2" strokeWidth="1.8" />
          <rect x="305" y="326" width="88" height="57" rx="7" fill={`url(#${uid}_cellGreen)`} stroke="#CCF4E2" strokeWidth="1.8" />
          <path d="M139 103h233" fill="none" stroke="#ECFFF6" strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" opacity=".8" />
        </svg>
      )
    case "slides":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "PPT 演示")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_slideCoral`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFE5D1" stopOpacity="1" />
              <stop offset="30%" stopColor="#FFA78A" stopOpacity="1" />
              <stop offset="70%" stopColor="#F58F6D" stopOpacity="1" />
              <stop offset="100%" stopColor="#FFC8AB" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_slideWhite`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFF9EE" stopOpacity="1" />
              <stop offset="40%" stopColor="#FFE8D7" stopOpacity="1" />
              <stop offset="100%" stopColor="#F9C6AA" stopOpacity="1" />
            </linearGradient>
            <radialGradient id={`${uid}_slideCircle`} cx="35%" cy="25%" r="80%">
              <stop offset="0%" stopColor="#FFF7EE" stopOpacity="1" />
              <stop offset="70%" stopColor="#FFE0CF" stopOpacity="1" />
              <stop offset="100%" stopColor="#FFC8AF" stopOpacity="1" />
            </radialGradient>
          </defs>
          <path d="M256 353v89m0-41-57 42m57-42 57 42" fill="none" stroke="#F5AE87" strokeWidth="24" strokeLinecap="round" strokeLinejoin="round" filter={`url(#${uid}_shadow)`} />
          <path d="M250 356v81m-2-27-48 34m60-37 48 35" fill="none" stroke="#FFE3CA" strokeWidth="6" strokeLinecap="round" strokeLinejoin="round" />
          <rect x="80" y="100" width="352" height="259" rx="49" fill={`url(#${uid}_slideCoral)`} stroke="#F5B293" strokeWidth="2.5" filter={`url(#${uid}_shadow)`} />
          <rect x="87" y="107" width="338" height="245" rx="43" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" />
          <path d="M85 326h342" fill="none" stroke="#FFE7D5" strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" opacity=".65" />
          <circle cx="329" cy="222" r="65" fill={`url(#${uid}_slideCircle)`} stroke="#FFF1E4" strokeWidth="2" />
          <path d="M126 199h101M126 244h94" fill="none" stroke={`url(#${uid}_slideWhite)`} strokeWidth="20" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      )
    case "pdf":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "PDF 阅读")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_pdfRose`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#F7DCE5" stopOpacity="1" />
              <stop offset="28%" stopColor="#D59AB1" stopOpacity="1" />
              <stop offset="62%" stopColor="#C47797" stopOpacity="1" />
              <stop offset="100%" stopColor="#EABACD" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_pdfFold`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#C786A0" stopOpacity="1" />
              <stop offset="47%" stopColor="#FFF2F6" stopOpacity="1" />
              <stop offset="100%" stopColor="#E3B0C5" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_bookmarkRose`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#F0779B" stopOpacity="1" />
              <stop offset="35%" stopColor="#CF315F" stopOpacity="1" />
              <stop offset="72%" stopColor="#AF1647" stopOpacity="1" />
              <stop offset="100%" stopColor="#E76A94" stopOpacity="1" />
            </linearGradient>
          </defs>
          <rect x="83" y="63" width="285" height="349" rx="53" fill={`url(#${uid}_pdfRose)`} stroke="#D299B1" strokeWidth="2" filter={`url(#${uid}_shadow)`} />
          <path d="M157 92h172l99 98v211c0 31-20 52-51 52H157c-31 0-51-21-51-52V144c0-31 20-52 51-52Z" fill={`url(#${uid}_pdfRose)`} stroke="#D5A1B7" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" filter={`url(#${uid}_shadow)`} />
          <path d="M157 99h169l95 94v207c0 28-18 45-45 45H158c-28 0-45-18-45-45V145c0-28 17-46 44-46Z" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M329 92v66c0 20 12 32 32 32h67Z" fill={`url(#${uid}_pdfFold)`} stroke="#E2B8CA" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M174 83h80v164l-40-29-40 29Z" fill={`url(#${uid}_bookmarkRose)`} stroke="#C86285" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M179 88h70v146l-35-25-35 25Z" fill="none" stroke="#F598B3" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M168 319h174M168 367h126" fill="none" stroke="#F9DDE8" strokeWidth="22" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      )
    case "markdown":
      return (
        <svg
          {...svgProps}
          viewBox="0 0 512 512"
          width={size}
          height={size}
          role={decorative ? undefined : 'img'}
          aria-label={decorative ? undefined : (ariaLabel ?? "Markdown 笔记")}
          aria-hidden={decorative ? true : undefined}
          className={mergedClassName}
          style={{ flexShrink: 0, display: 'block', ...style }}
        >
          <defs>
            <filter id={`${uid}_shadow`} x="-40%" y="-40%" width="180%" height="190%">
              <feGaussianBlur in="SourceAlpha" stdDeviation="8" />
              <feOffset dy="8" />
              <feColorMatrix values="0 0 0 0 0.24 0 0 0 0 0.32 0 0 0 0 0.52 0 0 0 .14 0" />
              <feMerge>
                <feMergeNode />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </filter>
            <linearGradient id={`${uid}_rim`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.98" />
              <stop offset="35%" stopColor="#FFFFFF" stopOpacity="0.56" />
              <stop offset="65%" stopColor="#FFFFFF" stopOpacity="0.16" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0.7" />
            </linearGradient>
            <linearGradient id={`${uid}_sheen`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="0.95" />
              <stop offset="40%" stopColor="#FFFFFF" stopOpacity="0.35" />
              <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
            </linearGradient>
            <linearGradient id={`${uid}_markdownPurple`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#E9E1FF" stopOpacity="1" />
              <stop offset="31%" stopColor="#BDA4F4" stopOpacity="1" />
              <stop offset="63%" stopColor="#9A7CE3" stopOpacity="1" />
              <stop offset="100%" stopColor="#CBB9F7" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_markdownFold`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#B598EE" stopOpacity="1" />
              <stop offset="45%" stopColor="#F4EDFF" stopOpacity="1" />
              <stop offset="100%" stopColor="#C9B5F1" stopOpacity="1" />
            </linearGradient>
            <linearGradient id={`${uid}_hashWhite`} x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#FFFFFF" stopOpacity="1" />
              <stop offset="48%" stopColor="#EEE9FF" stopOpacity="1" />
              <stop offset="100%" stopColor="#D4C6F6" stopOpacity="1" />
            </linearGradient>
          </defs>
          <path d="M151 75h149l101 101v223c0 31-20 51-51 51H151c-31 0-51-20-51-51V126c0-31 20-51 51-51Z" fill={`url(#${uid}_markdownPurple)`} stroke="#B29AE8" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" filter={`url(#${uid}_shadow)`} />
          <path d="M151 82h146l97 97v218c0 29-18 46-46 46H153c-29 0-46-17-46-46V128c0-29 17-46 44-46Z" fill="none" stroke={`url(#${uid}_rim)`} strokeWidth="5" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M300 75v70c0 20 11 31 31 31h70Z" fill={`url(#${uid}_markdownFold)`} stroke="#C2ADF0" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M211 155 184 267M268 155l-27 112M172 193h122M161 237h121" fill="none" stroke={`url(#${uid}_hashWhite)`} strokeWidth="23" strokeLinecap="round" strokeLinejoin="round" />
          <path d="M162 330h174M162 374h174" fill="none" stroke="#ECE5FC" strokeWidth="21" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      )
  }
})
