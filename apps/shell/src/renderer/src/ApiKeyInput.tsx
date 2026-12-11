import { useEffect, useState } from 'react'
import { V2Icon } from '@neuprose/ui'
import { useI18n } from './locale'

export interface ApiKeyInputProps {
  id?: string
  ariaLabel?: string
  value: string
  placeholder?: string
  onChange: (value: string) => void
}

/** 密钥输入框：默认掩码，支持切换明文查看，并在组件失焦或窗口失焦/隐藏时自动重新遮罩。 */
export function ApiKeyInput({
  id,
  ariaLabel,
  value,
  placeholder,
  onChange,
}: ApiKeyInputProps) {
  const { lang } = useI18n()
  const zh = lang.toLowerCase().startsWith('zh')
  const [visible, setVisible] = useState(false)

  // 窗口失去焦点或页面不可见时自动重新遮罩
  useEffect(() => {
    if (!visible) return
    const hide = () => setVisible(false)
    const onVisibilityChange = () => {
      if (document.hidden || document.visibilityState === 'hidden') setVisible(false)
    }
    window.addEventListener('blur', hide)
    document.addEventListener('visibilitychange', onVisibilityChange)
    return () => {
      window.removeEventListener('blur', hide)
      document.removeEventListener('visibilitychange', onVisibilityChange)
    }
  }, [visible])

  const toggleLabel = visible
    ? (zh ? '隐藏密钥' : 'Hide key')
    : (zh ? '显示密钥' : 'Show key')

  return (
    <div
      className="set-key-field"
      onBlur={(e) => {
        // 仅在焦点离开整个输入框与眼睛按钮组合（含无目标失焦）时重新遮罩
        if (!visible) return
        const next = e.relatedTarget
        if (!(next instanceof Node) || !e.currentTarget.contains(next)) {
          setVisible(false)
        }
      }}
    >
      <input
        id={id}
        aria-label={ariaLabel}
        className="as-v2-input as-v2-input--compact set-input set-key-input"
        type={visible ? 'text' : 'password'}
        value={value}
        placeholder={placeholder}
        spellCheck={false}
        autoComplete="off"
        onChange={(e) => onChange(e.target.value)}
      />
      <button
        type="button"
        className="set-key-toggle"
        aria-label={toggleLabel}
        aria-pressed={visible}
        aria-controls={id}
        title={toggleLabel}
        onClick={() => setVisible((current) => !current)}
      >
        <V2Icon name={visible ? 'eye-off' : 'eye'} size={14} />
      </button>
    </div>
  )
}
