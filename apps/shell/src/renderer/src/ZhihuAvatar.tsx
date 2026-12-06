import { useState } from 'react'
import type { CSSProperties } from 'react'

/** Round avatar with an initial fallback (also used while the image loads or when it fails). */
export function ZhihuAvatar({ src, name, size, className }: {
  src?: string | undefined
  name: string
  size: number
  className?: string
}) {
  const [failed, setFailed] = useState<string>()
  const initial = Array.from(name.trim())[0]?.toUpperCase() ?? '?'
  const showImage = !!src && failed !== src
  return (
    <span className={`zp-avatar${className ? ` ${className}` : ''}`} style={{ '--zp-avatar': `${size}px` } as CSSProperties}
      aria-hidden="true">
      <span className="zp-avatar-initial">{initial}</span>
      {showImage && <img src={src} alt="" referrerPolicy="no-referrer" draggable={false} decoding="async"
        onError={() => setFailed(src)} />}
    </span>
  )
}
