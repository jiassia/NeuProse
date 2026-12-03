import type { EditorState } from '@codemirror/state'
import { AgentWorkspaceAuthorityError } from '@neuprose/electron-utils/agent-workspace-wire'
import type { AgentNativeCheckpointAdapter } from '@neuprose/electron-utils/agent-workspace-wire'
import type { LatexFileContent, LatexWorkspace } from '../../shared/ipc'

interface Item { id: string; path: string; disk: string; text: string; anchor: number; head: number }
interface Snapshot { project: string; root: string; files: Item[] }
interface Dependencies {
  workspace(): LatexWorkspace | null
  blocked(): boolean
  revision(): string
  root(): string
  setRoot(id: string): void
  canSetRoot(): boolean
  dirtyIds(): readonly string[]
  buffer(id: string): { state: EditorState; diskRevision: string; writable: boolean; savedText?: string | null } | undefined
  apply(id: string, expected: EditorState, edits: readonly { from: number; to: number; insert: string }[], selection?: { anchor: number; head: number }): boolean
  read(id: string): Promise<LatexFileContent>
}
const reject = (message: string): never => { throw new AgentWorkspaceAuthorityError('CHECKPOINT_CONFLICT', message, 'none') }
const source = /\.(?:tex|ltx|bib|cls|sty|bst|def|cfg|dtx|ins)$/i
export function projectCheckpoint(deps: Dependencies) {
  const project = () => deps.workspace() ?? reject('项目已关闭。')
  function live(id: string) {
    const file = project().files.find(f => f.id === id && f.kind === 'text' && source.test(f.relativePath)), buffer = deps.buffer(id)
    if (!file || !buffer?.writable || buffer.state.readOnly || typeof buffer.savedText !== 'string') return reject('受影响的源码已关闭、不可写或存在冲突。')
    return { file, buffer }
  }
  function capture(): Snapshot {
    if (deps.blocked()) return reject('项目正在切换或编辑状态被锁定。')
    let total = 0
    const files = [...deps.dirtyIds()].sort().map(id => {
      const { file, buffer } = live(id), text = buffer.state.doc.toString(), { anchor, head } = buffer.state.selection.main
      if ((total += text.length) > 4000000 || text.length > 512000) return reject('未保存源码超过检查点预算。')
      return { id, path: file.relativePath, disk: buffer.diskRevision, text, anchor, head }
    })
    return { project: project().projectId, root: deps.root(), files }
  }
  function validate(value: unknown): Snapshot {
    const snap = value as Snapshot
    if (deps.blocked() || !snap || snap.project !== project().projectId || !Array.isArray(snap.files) || snap.files.length > 1024 || typeof snap.root !== 'string') return reject('检查点不属于当前项目或无法恢复。')
    if (snap.root !== deps.root() && (!deps.canSetRoot() || !project().files.some(f => f.id === snap.root && f.kind === 'text' && /\.(?:tex|ltx)$/i.test(f.relativePath)))) return reject('主文件已改变或不可恢复。')
    const seen = new Set<string>(); let total = 0
    for (const item of snap.files) {
      if (!item || typeof item.id !== 'string' || seen.has(item.id)) return reject('检查点文件条目无效。')
      seen.add(item.id)
      const { file, buffer } = live(item.id)
      if (file.relativePath !== item.path || buffer.diskRevision !== item.disk || typeof item.text !== 'string' || item.text.length > 512000 || (total += item.text.length) > 4000000 || /[\0\r\uD800-\uDFFF]/u.test(item.text)) return reject('文件身份、磁盘版本或内容不匹配。')
      if ([item.anchor, item.head].some(n => !Number.isSafeInteger(n) || n < 0 || n > item.text.length || /[\uD800-\uDBFF]/.test(item.text.charAt(n - 1)) && /[\uDC00-\uDFFF]/.test(item.text.charAt(n)))) return reject('检查点选区无效。')
    }
    return snap
  }
  function plan(value: unknown) {
    const snap = validate(value), wanted = new Map(snap.files.map(item => [item.id, item]))
    const items = [...new Set([...deps.dirtyIds(), ...wanted.keys()])].map(id => {
      const { buffer, file } = live(id), saved = wanted.get(id)
      return { id, path: file.relativePath, disk: buffer.diskRevision, state: buffer.state, text: saved?.text ?? buffer.savedText!, selection: saved ? { anchor: saved.anchor, head: saved.head } : undefined }
    })
    return { items, snap }
  }
  const adapter: AgentNativeCheckpointAdapter = {
    adapterVersion: 'latex-cm-v3', components: ['project-source-buffers', 'root-file'],
    capture() {
      const state = capture()
      return { state, fingerprint: { ...state, files: state.files.map(({ anchor: _a, head: _h, ...item }) => item) }, complete: true }
    },
    validate,
    restore(value) {
      const { items, snap } = plan(value)
      for (const item of items) {
        const { state } = item
        if (item.text === state.doc.toString() && (!item.selection || item.selection.anchor === state.selection.main.anchor && item.selection.head === state.selection.main.head)) continue
        if (!deps.apply(item.id, state, [{ from: 0, to: state.doc.length, insert: item.text }], item.selection)) return reject('编辑器状态已改变，未能提交恢复。')
      }
      if (snap.root !== deps.root()) deps.setRoot(snap.root)
    },
  }
  async function verifyDisk(value: unknown) {
    const before = deps.revision(), { items } = plan(value)
    for (const item of items) {
      const disk = await deps.read(item.id), { buffer, file } = live(item.id)
      if (before !== deps.revision() || disk.fileId !== item.id || disk.revision !== item.disk || disk.readOnlyReason || buffer.state !== item.state || file.relativePath !== item.path) return reject('磁盘、项目或缓冲区在恢复前已改变。')
    }
    validate(value)
  }
  return { adapter, verifyDisk }
}
