import { existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { homedir, tmpdir } from 'node:os'
import { createHash } from 'node:crypto'
import * as opentype from 'opentype.js'
import type { EmbeddedFontFace } from '@neuprose/pptx-engine'
import {
  OpentypeMetrics,
  HeuristicMetrics,
  type FontMetricsProvider,
  type OpentypeFontLike,
  type RunStyle,
} from '@neuprose/pptx-render'
import { classifyCjkScript, classifyCjkScriptByNameScript } from '../shared/cjk-script'
import { scanFontDirs, type ScanTask } from './font-scan'
import {
  initShapedMetrics,
  shapedMeasure,
  shapedFamily,
  complexScriptOf,
  type ShapedPrefFace,
  gtMeasure,
} from './shaped-metrics'
import carlitoRegular from '@neuprose/ui/fonts/Carlito-Regular.ttf?asset'
import carlitoBold from '@neuprose/ui/fonts/Carlito-Bold.ttf?asset'
import carlitoItalic from '@neuprose/ui/fonts/Carlito-Italic.ttf?asset'
import carlitoBoldItalic from '@neuprose/ui/fonts/Carlito-BoldItalic.ttf?asset'

const BUNDLED_FONTS: Record<string, string> = {
  'Carlito-Regular': carlitoRegular,
  'Carlito-Bold': carlitoBold,
  'Carlito-Italic': carlitoItalic,
  'Carlito-BoldItalic': carlitoBoldItalic,
}

let userFontDir: string | null = null
export function setUserFontDir(dir: string): void {
  userFontDir = dir
}
export function getUserFontDir(): string | null {
  return userFontDir
}

const EMBEDDED_FONT_DIR = join(tmpdir(), 'neuprose-embedded-fonts')

const embeddedFaces = new Map<string, Map<string, string>>()

export function registerEmbeddedFonts(faces: EmbeddedFontFace[]): boolean {
  let added = false
  for (const f of faces) {
    const key = norm(f.typeface)
    if (!key) continue
    const styleKey =
      (f.style === 'bold' || f.style === 'boldItalic' ? '1' : '0') +
      (f.style === 'italic' || f.style === 'boldItalic' ? '1' : '0')
    let perStyle = embeddedFaces.get(key)
    if (!perStyle) {
      perStyle = new Map()
      embeddedFaces.set(key, perStyle)
    }
    if (perStyle.has(styleKey)) continue
    const path = join(
      EMBEDDED_FONT_DIR,
      `${createHash('sha256').update(f.sfnt).digest('hex').slice(0, 32)}.ttf`,
    )
    try {
      mkdirSync(EMBEDDED_FONT_DIR, { recursive: true })
      if (!existsSync(path)) writeFileSync(path, f.sfnt)
    } catch {
      continue
    }
    perStyle.set(styleKey, path)
    added = true
  }
  return added
}

function fontDirs(): string[] {
  switch (process.platform) {
    case 'darwin':
      return [
        '/System/Library/Fonts',
        '/System/Library/Fonts/Supplemental',
        '/Library/Fonts',
        join(homedir(), 'Library/Fonts'),
      ]
    case 'win32':
      return ['C:\\Windows\\Fonts', join(homedir(), 'AppData/Local/Microsoft/Windows/Fonts')]
    default:
      return ['/usr/share/fonts', '/usr/local/share/fonts', join(homedir(), '.fonts')]
  }
}

function officeFontDirs(): string[] {
  if (process.platform !== 'darwin') return []
  return ['Microsoft PowerPoint', 'Microsoft Word', 'Microsoft Excel'].map((app) =>
    join('/Applications', `${app}.app`, 'Contents/Resources/DFonts'),
  )
}

const APPLE_ASSETS_V2 = '/System/Library/AssetsV2'
const APPLE_FONT_SUBSETS =
  '/System/Library/PrivateFrameworks/FontServices.framework/Versions/A/Resources/Fonts/Subsets'

export function appleFontAssetRoots(assetsV2: string = APPLE_ASSETS_V2): string[] {
  const roots: Array<{ path: string; ver: number }> = []
  for (const base of [assetsV2, join(assetsV2, 'PreinstalledAssetsV2/InstallWithOs')]) {
    try {
      for (const d of readdirSync(base)) {
        const m = /^com_apple_MobileAsset_Font(\d+)$/.exec(d)
        if (m) roots.push({ path: join(base, d), ver: Number(m[1]) })
      }
    } catch {

    }
  }

  return roots.sort((a, b) => b.ver - a.ver).map((r) => r.path)
}

function appleFontAssetDirs(): string[] {
  if (process.platform !== 'darwin') return []
  const dirs: string[] = []
  for (const root of appleFontAssetRoots()) {
    try {
      for (const d of readdirSync(root)) dirs.push(join(root, d, 'AssetData'))
    } catch {

    }
  }
  dirs.push(APPLE_FONT_SUBSETS)
  return dirs
}

function cloudFontBase(): string | undefined {
  switch (process.platform) {
    case 'darwin':
      return join(homedir(), 'Library/Group Containers/UBF8T346G9.Office/FontCache')
    case 'win32':
      return join(homedir(), 'AppData/Local/Microsoft/FontCache')
    default:
      return undefined
  }
}

const SCAN_DEADLINE_MS = 3000

function norm(s: string): string {
  return s
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[\s\-_]/g, '')
}

const YU_GOTHIC = ['YuGothM', 'YuGothB', 'YuGothR', 'YuGothic']
const YU_MINCHO = ['YuMin', 'YuMinDB', 'YuMincho']
const MEIRYO = ['Meiryo']
const MS_GOTHIC = ['MSGothic']
const MS_MINCHO = ['MSMincho']

const HIRAGINO_SANS = ['ヒラギノ角ゴシック', 'ヒラギノ角ゴシック W3']
const HIRAGINO_MINCHO = ['ヒラギノ明朝 ProN']
const SCRIPT_FALLBACK_KEYS = new Set([...HIRAGINO_SANS, ...HIRAGINO_MINCHO].map((f) => norm(f)))

const ALIASES: Record<string, string[]> = {
  宋体: ['SimSun', 'Songti'],
  黑体: ['SimHei', 'Heiti SC'],
  微软雅黑: ['Microsoft YaHei', 'MSYH'],

  'microsoft yahei': ['MSYH', '微软雅黑'],
  楷体: ['KaiTi', 'Kaiti SC'],
  仿宋: ['FangSong', 'STFangsong'],
  helvetica: ['Arial'],
  'helvetica neue': ['Arial'],
  'arial rounded mt bold': ['Arial Rounded Bold'],
  calibri: ['Carlito', 'Arial'],
  'calibri light': ['Carlito', 'Arial'],

  'lucida sans unicode': ['Lucida Grande', 'Arial'],
  'lucida sans': ['Lucida Grande', 'Arial'],

  'yu gothic': [...YU_GOTHIC, ...HIRAGINO_SANS],

  'yu gothic ui': [...YU_GOTHIC, ...HIRAGINO_SANS],
  游ゴシック: [...YU_GOTHIC, ...HIRAGINO_SANS],
  游ゴシック体: [...YU_GOTHIC, ...HIRAGINO_SANS],
  'yu mincho': [...YU_MINCHO, ...HIRAGINO_MINCHO],
  游明朝: [...YU_MINCHO, ...HIRAGINO_MINCHO],
  meiryo: [...MEIRYO, ...HIRAGINO_SANS],
  メイリオ: [...MEIRYO, ...HIRAGINO_SANS],

  'meiryo ui': [...MEIRYO, ...HIRAGINO_SANS],
  'ms gothic': [...MS_GOTHIC, ...HIRAGINO_SANS],
  'ms pgothic': [...MS_GOTHIC, ...HIRAGINO_SANS],
  'ms ui gothic': [...MS_GOTHIC, ...HIRAGINO_SANS],
  'ms ゴシック': [...MS_GOTHIC, ...HIRAGINO_SANS],
  'ms pゴシック': [...MS_GOTHIC, ...HIRAGINO_SANS],
  'ms mincho': [...MS_MINCHO, ...HIRAGINO_MINCHO],
  'ms pmincho': [...MS_MINCHO, ...HIRAGINO_MINCHO],
  'ms 明朝': [...MS_MINCHO, ...HIRAGINO_MINCHO],
  'ms p明朝': [...MS_MINCHO, ...HIRAGINO_MINCHO],
  'hiragino sans': HIRAGINO_SANS,
  'hiragino kaku gothic pron': HIRAGINO_SANS,
  'hiragino kaku gothic pro': HIRAGINO_SANS,
  ヒラギノ角ゴシック: HIRAGINO_SANS,
  'hiragino mincho pron': HIRAGINO_MINCHO,
  'hiragino mincho pro': HIRAGINO_MINCHO,
  ヒラギノ明朝: HIRAGINO_MINCHO,

  'malgun gothic': ['Malgun', 'MalgunBD'],
  '맑은 고딕': ['Malgun Gothic', 'Malgun'],
  바탕: ['Batang'],
  바탕체: ['Batang'],
  batangche: ['Batang'],
  gungsuh: ['Batang'],
  궁서: ['Batang'],
  굴림: ['Gulim'],
  gulimche: ['Gulim'],
  dotum: ['Gulim'],
  돋움: ['Gulim'],

  나눔고딕: ['NanumGothic'],
  나눔바른고딕: ['NanumBarunGothic', 'NanumGothic'],
  나눔명조: ['NanumMyeongjo'],
  나눔스퀘어: ['NanumSquare', 'NanumGothic'],

  'microsoft jhenghei': ['MSJH'],
  微軟正黑體: ['Microsoft JhengHei', 'MSJH'],
  pmingliu: ['MingLiU'],
  新細明體: ['PMingLiU', 'MingLiU'],
  細明體: ['MingLiU'],
  'dfkai-sb': ['KaiU', 'BiauKai'],
  標楷體: ['DFKai-SB', 'KaiU', 'BiauKai'],
  'pingfang tc': ['PingFang'],
  'pingfang sc': ['PingFang'],
  'heiti tc': ['STHeiti Light', 'STHeiti Medium'],
  'heiti sc': ['STHeiti Light', 'STHeiti Medium'],
  'songti tc': ['Songti'],
  'songti sc': ['Songti'],
  宋體: ['Songti', 'PMingLiU', 'MingLiU'],
}
const ALIAS_MAP = new Map(Object.entries(ALIASES).map(([k, v]) => [norm(k), v]))
const aliasesOf = (family: string): string[] => ALIAS_MAP.get(norm(family)) ?? []

const VARIABLE_SUFFIX_RE = /\s+(?:variable|vf)$/i
function variableTwinsOf(family: string): string[] {
  const f = family.trim()
  const m = VARIABLE_SUFFIX_RE.exec(f)
  if (m) return [f.slice(0, m.index).trim()].filter(Boolean)
  return [`${f} Variable`, `${f} VF`]
}

const SERIF_RE =
  /serif|roman|garamond|georgia|playfair|didot|bodoni|baskerville|caslon|palatino|antiqua|minion|lora|merriweather|crimson|spectral|charter|literata|song|songti|宋|mincho|明朝|ming|batang|바탕|myeongjo|명조|gungsuh|궁서|細明|標楷|儷宋/i
const MONO_RE = /mono|courier|consolas|menlo|monaco|code|typewriter/i

const SYMBOL_BULLET_GLYPH_RE = /^[•■□▪▫▲►▼◄◊○●◘◙]+$/

const SUBSTITUTES: Record<'serif' | 'sans' | 'mono', string[]> = {
  serif: ['Calibri', 'Georgia', 'Times New Roman'],
  sans: ['Calibri', 'Arial', 'Verdana'],
  mono: ['Calibri', 'Courier New'],
}

function classifyFamily(family: string): 'serif' | 'sans' | 'mono' {
  if (MONO_RE.test(family)) return 'mono'
  if (SERIF_RE.test(family)) return 'serif'
  return 'sans'
}

const WEIGHT_SUFFIX_RE =
  /\s+(?:\d+\s+)?(?:(?:ultra|extra|semi|demi)[- ]?(?:light|bold)|thin|hairline|extralight|ultralight|light|semilight|book|roman|regular|normal|medium|semibold|demibold|extrabold|ultrabold|black|heavy)$/i

function baseFamilyOf(family: string): string | undefined {
  const m = WEIGHT_SUFFIX_RE.exec(family.trim())
  const base = m ? family.trim().slice(0, m.index).trim() : ''
  return base || undefined
}

const WEIGHT_TARGETS: Array<[RegExp, number]> = [
  [/thin|hairline/i, 100],
  [/(?:ultra|extra)[- ]?light/i, 200],
  [/semi[- ]?light/i, 350],
  [/light/i, 300],
  [/book|roman|regular|normal/i, 400],
  [/medium/i, 500],
  [/(?:semi|demi)[- ]?bold/i, 600],
  [/(?:ultra|extra)[- ]?bold/i, 800],
  [/black|heavy/i, 900],
]
function weightTargetOf(family: string): number | undefined {
  const m = WEIGHT_SUFFIX_RE.exec(family.trim())
  if (!m) return undefined
  const suffix = family.trim().slice(m.index)
  for (const [re, w] of WEIGHT_TARGETS) if (re.test(suffix)) return w
  return undefined
}

function substitutesFor(
  family: string,
  substScript?: 'ja' | 'ko' | 'sc' | 'tc',
  latinOnly?: boolean,
): string[] {

  const script =
    substScript ?? (latinOnly ? classifyCjkScriptByNameScript(family) : classifyCjkScript(family))
  if (!script) return SUBSTITUTES[classifyFamily(family)]
  const serif = SERIF_RE.test(family)
  const mac = process.platform === 'darwin'
  switch (script) {
    case 'sc':

      return serif
        ? mac
          ? ['Songti SC', 'SimSun']
          : ['SimSun']
        : mac
          ? ['Microsoft YaHei', 'PingFang SC', 'Heiti SC']
          : ['Microsoft YaHei', 'DengXian', 'SimSun']
    case 'ja':
      return serif
        ? mac
          ? ['Hiragino Mincho ProN']
          : ['Yu Mincho', 'MS Mincho']
        : mac
          ?

            ['Yu Gothic', 'Hiragino Sans']
          : ['Yu Gothic', 'Meiryo', 'MS Gothic']
    case 'ko':

      return serif
        ? mac
          ? ['Batang', 'AppleMyungjo', 'Apple SD Gothic Neo']
          : ['Batang', 'Malgun Gothic']
        : mac
          ? ['Malgun Gothic', 'Apple SD Gothic Neo', 'AppleGothic']
          : ['Malgun Gothic', 'Gulim']
    case 'tc':
      return serif
        ? mac
          ? ['Songti TC']
          : ['PMingLiU', 'Microsoft JhengHei']
        : mac
          ? ['PingFang TC', 'Heiti TC', 'Songti TC']
          : ['Microsoft JhengHei']
  }
}

interface FaceInfo {

  offset: number

  display: string

  famKeys: string[]

  styleText: string

  weight?: number
}

function readNameStrings(
  buf: Buffer,
  nameOff: number,
): { families: string[]; subfamilies: string[] } {
  const families: string[] = []
  const subfamilies: string[] = []
  const count = buf.readUInt16BE(nameOff + 2)
  const strBase = nameOff + buf.readUInt16BE(nameOff + 4)
  for (let i = 0; i < count; i++) {
    const r = nameOff + 6 + 12 * i
    const platform = buf.readUInt16BE(r)
    const encoding = buf.readUInt16BE(r + 2)
    const nameId = buf.readUInt16BE(r + 6)
    if (nameId !== 1 && nameId !== 2 && nameId !== 16 && nameId !== 17) continue
    const len = buf.readUInt16BE(r + 8)
    const off = strBase + buf.readUInt16BE(r + 10)
    if (off + len > buf.length) continue
    let s: string
    if (platform === 0 || platform === 3) {
      s = Buffer.from(buf.subarray(off, off + len))
        .swap16()
        .toString('utf16le')
    } else if (platform === 1 && encoding === 0) {
      s = buf.toString('latin1', off, off + len)
    } else {
      continue
    }
    if (!s) continue
    const list = nameId === 1 || nameId === 16 ? families : subfamilies
    if (!list.includes(s)) list.push(s)
  }
  return { families, subfamilies }
}

function readFaceDir(buf: Buffer): FaceInfo[] {
  const offsets =
    buf.toString('ascii', 0, 4) === 'ttcf'
      ? Array.from({ length: buf.readUInt32BE(8) }, (_, i) => buf.readUInt32BE(12 + 4 * i))
      : [0]
  return offsets.map((offset) => {
    let families: string[] = []
    let subfamilies: string[] = []
    let weight: number | undefined
    try {
      const numTables = buf.readUInt16BE(offset + 4)
      for (let t = 0; t < numTables; t++) {
        const e = offset + 12 + 16 * t
        const tag = buf.toString('ascii', e, e + 4)
        if (tag === 'name') {
          ;({ families, subfamilies } = readNameStrings(buf, buf.readUInt32BE(e + 8)))
        } else if (tag === 'OS/2') {

          const w = buf.readUInt16BE(buf.readUInt32BE(e + 8) + 4)
          if (w >= 1 && w <= 1000) weight = w
        }
      }
    } catch {

    }
    const ascii = families.find((f) => /^[\x20-\x7e]+$/.test(f))
    return {
      offset,
      display: ascii ?? families[0] ?? '',
      famKeys: families.map(norm),
      styleText: norm([...families, ...subfamilies].join(' ')),
      ...(weight != null ? { weight } : {}),
    }
  })
}

const LAYOUT_TABLES: ReadonlySet<string> = new Set(['GSUB', 'GPOS', 'GDEF'])

function emptyGvar(axisCount: number): Buffer {
  const b = Buffer.alloc(22)
  b.writeUInt16BE(1, 0)
  b.writeUInt16BE(axisCount, 4)
  b.writeUInt32BE(20, 16)
  return b
}

const metricsOnlyTableName = (tag: string) => tag === 'gvar' || tag === 'cvar'

export function extractFace(
  buf: Buffer,
  offset: number,
  drop?: ReadonlySet<string>,
  metricsOnly = false,
): ArrayBuffer {
  const isTtc = buf.toString('ascii', 0, 4) === 'ttcf'
  const faceOff = isTtc ? offset : 0
  const numTables = buf.readUInt16BE(faceOff + 4)
  const entries: Array<{
    dirPos: number
    tOff: number
    tLen: number
    newOff: number
    stub?: Buffer
  }> = []
  let axisCount = 0
  let rewriteVariations = false
  for (let t = 0; t < numTables; t++) {
    const e = faceOff + 12 + 16 * t
    const tag = buf.toString('ascii', e, e + 4)
    if (drop?.has(tag)) continue
    if (tag === 'fvar') axisCount = buf.readUInt16BE(buf.readUInt32BE(e + 8) + 8)
    if (metricsOnly && metricsOnlyTableName(tag)) rewriteVariations = true
    if (metricsOnly && tag === 'cvar') continue
    entries.push({
      dirPos: e,
      tOff: buf.readUInt32BE(e + 8),
      tLen: buf.readUInt32BE(e + 12),
      newOff: 0,
    })
  }
  if (!isTtc && !drop && !rewriteVariations) {
    return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer
  }
  if (rewriteVariations) {
    for (const e of entries) {
      if (buf.toString('ascii', e.dirPos, e.dirPos + 4) !== 'gvar') continue
      e.stub = emptyGvar(axisCount)
      e.tLen = e.stub.length
    }
  }
  let total = 12 + 16 * entries.length
  for (const e of entries) {
    e.newOff = total
    total += (e.tLen + 3) & ~3
  }
  const out = Buffer.alloc(total)
  buf.copy(out, 0, faceOff, faceOff + 4)
  out.writeUInt16BE(entries.length, 4)
  const pow = 2 ** Math.floor(Math.log2(entries.length || 1))
  out.writeUInt16BE(pow * 16, 6)
  out.writeUInt16BE(Math.log2(pow), 8)
  out.writeUInt16BE(entries.length * 16 - pow * 16, 10)
  for (let t = 0; t < entries.length; t++) {
    const e = entries[t]!
    buf.copy(out, 12 + 16 * t, e.dirPos, e.dirPos + 8)
    out.writeUInt32BE(e.newOff, 12 + 16 * t + 8)
    out.writeUInt32BE(e.tLen, 12 + 16 * t + 12)
    if (e.stub) e.stub.copy(out, e.newOff)
    else buf.copy(out, e.newOff, e.tOff, e.tOff + e.tLen)
  }
  return out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength) as ArrayBuffer
}

function rankFaces(
  faces: FaceInfo[],
  wantKey: string,
  style: RunStyle,
  origKey?: string,

  requestWeight?: number,
): FaceInfo[] {
  const reqTarget = requestWeight ?? (style.bold ? 700 : 400)
  const styleKeys =
    style.bold && style.italic
      ? ['bolditalic']
      : style.bold
        ? ['bold', 'w6']
        : style.italic
          ? ['italic', 'oblique']
          : ['regular', 'w3', 'medium']

  const avoidKeys = [
    ...(style.italic ? [] : ['italic', 'oblique']),

    ...(style.bold || reqTarget >= 500 ? [] : ['bold']),
  ]

  const score = (f: FaceInfo) =>
    (f.display.startsWith('.') ? -4 : 0) +
    (origKey && f.famKeys.some((k) => k === origKey) ? 4 : 0) -
    (origKey && f.famKeys.some((k) => k !== origKey && k.startsWith(origKey)) ? 1 : 0) +

    (origKey && origKey !== wantKey && f.styleText.includes(origKey) ? 3 : 0) +
    (f.famKeys.some((k) => k === wantKey || k.startsWith(wantKey)) ? 2 : 0) +
    (styleKeys.some((s) => f.styleText.includes(s)) ? 1 : 0) +

    (reqTarget === 400 && styleKeys[0] === 'regular' && /regular|book/.test(f.styleText) ? 1 : 0) -
    (avoidKeys.some((s) => f.styleText.includes(s)) ? 2 : 0) -

    (f.weight != null ? Math.abs(f.weight - reqTarget) / 1000 : 0.05)
  return [...faces].sort((a, b) => score(b) - score(a))
}

class FontRegistry {

  private index = new Map<string, string>()

  private cloud = new Map<string, string[]>()

  private privateDirs: string[] = []

  private faceDirs = new Map<string, FaceInfo[]>()

  private parsed = new Map<string, OpentypeFontLike | null>()
  private indexed = false

  private addFlatDir(dir: string, files: string[]): void {
    for (const name of files) {
      const m = /^(.+)\.(ttf|otf|ttc|otc)$/i.exec(name)
      if (!m) continue

      const key = norm(m[1]!.replace(/\[[^\]]*\]$/, ''))
      if (!this.index.has(key)) this.index.set(key, join(dir, name))
    }
  }

  private buildIndex(): void {
    if (this.indexed) return
    this.indexed = true
    for (const [name, path] of Object.entries(BUNDLED_FONTS)) {
      this.index.set(norm(name), path)
    }

    const flat = fontDirs()
    if (userFontDir) {
      this.privateDirs.push(userFontDir)
      flat.push(userFontDir)
    }
    for (const dir of officeFontDirs()) {
      this.privateDirs.push(dir)
      flat.push(dir)
    }

    this.privateDirs.push(`${APPLE_ASSETS_V2}/`, APPLE_FONT_SUBSETS, EMBEDDED_FONT_DIR)
    flat.push(...appleFontAssetDirs())
    const tasks: ScanTask[] = flat.map((dir) => ({ kind: 'flat', dir }))
    const cloudBase = cloudFontBase()
    if (cloudBase) tasks.push({ kind: 'cloud', base: cloudBase, sub: 'CloudFonts' })
    const results = scanFontDirs(tasks, SCAN_DEADLINE_MS)
    tasks.forEach((task, i) => {
      const r = results[i]
      if (!r) return
      if (task.kind === 'flat' && r.kind === 'flat') {
        this.addFlatDir(task.dir, r.files)
        return
      }
      if (r.kind !== 'cloud') return
      for (const { root, families } of r.roots) {
        this.privateDirs.push(root)
        for (const [fam, paths] of families) {
          const key = norm(fam)
          this.cloud.set(key, [...(this.cloud.get(key) ?? []), ...paths])
        }
      }
    })
  }

  isPrivate(path: string): boolean {
    return this.privateDirs.some((d) => path.startsWith(d))
  }

  private facesOf(path: string): FaceInfo[] {
    const cached = this.faceDirs.get(path)
    if (cached) return cached
    let faces: FaceInfo[]
    try {
      faces = readFaceDir(readFileSync(path))
    } catch {
      faces = []
    }
    this.faceDirs.set(path, faces)
    return faces
  }

  private parseFace(path: string, offset: number): OpentypeFontLike | null {
    const key = `${path}#${offset}`
    const cached = this.parsed.get(key)
    if (cached !== undefined) return cached
    let font: OpentypeFontLike | null
    try {
      const buf = readFileSync(path)

      try {
        font = opentype.parse(extractFace(buf, offset, undefined, true), {
          lowMemory: true,
        }) as unknown as OpentypeFontLike
      } catch {

        font = opentype.parse(extractFace(buf, offset, LAYOUT_TABLES, true), {
          lowMemory: true,
        }) as unknown as OpentypeFontLike
      }
    } catch {
      font = null
    }
    this.parsed.set(key, font)
    return font
  }

  private loadBest(
    path: string,
    wantKey: string,
    style: RunStyle,
    origKey?: string,
    requestWeight?: number,
  ): { font: OpentypeFontLike; family: string; path: string; offset: number } | undefined {
    for (const face of rankFaces(this.facesOf(path), wantKey, style, origKey, requestWeight)) {
      const font = this.parseFace(path, face.offset)
      if (font) return { font, family: face.display, path, offset: face.offset }
    }
    return undefined
  }

  private loadBestCloud(
    paths: string[],
    wantKey: string,
    style: RunStyle,
    origKey?: string,
    requestWeight?: number,
  ): { font: OpentypeFontLike; family: string; path: string; offset: number } | undefined {
    const all = paths.flatMap((p) => this.facesOf(p).map((face) => ({ path: p, face })))
    const ranked = rankFaces(
      all.map((x) => x.face),
      wantKey,
      style,
      origKey,
      requestWeight,
    )
    for (const face of ranked) {
      const path = all.find((x) => x.face === face)!.path
      const font = this.parseFace(path, face.offset)
      if (font) return { font, family: face.display, path, offset: face.offset }
    }
    return undefined
  }

  private tryEmbedded(
    origKey: string,
    style: RunStyle,
  ): { font: OpentypeFontLike; family: string; path: string; offset: number } | undefined {
    const perStyle = embeddedFaces.get(origKey)
    if (!perStyle) return undefined
    const want = `${style.bold ? 1 : 0}${style.italic ? 1 : 0}`
    for (const k of [...new Set([want, `${want[0]}0`, `0${want[1]}`, '00', ...perStyle.keys()])]) {
      const path = perStyle.get(k)
      if (!path) continue
      const hit = this.loadBest(path, origKey, style, origKey, weightTargetOf(style.fontFamily))

      if (hit) return { ...hit, family: hit.family || style.fontFamily }
    }
    return undefined
  }

  resolve(style: RunStyle):
    | {
        font: OpentypeFontLike
        family: string
        path: string
        offset: number

        substituted?: boolean
      }
    | undefined {
    this.buildIndex()
    const candidates: string[] = []
    const seen = new Set<string>()
    const push = (f: string) => {
      const k = norm(f)
      if (k && !seen.has(k)) {
        seen.add(k)
        candidates.push(f)
      }
    }
    push(style.fontFamily)
    for (const a of aliasesOf(style.fontFamily)) push(a)
    for (const v of variableTwinsOf(style.fontFamily)) push(v)

    const substituteStart = candidates.length
    for (const s of substitutesFor(style.fontFamily, style.substScript, style.latinOnly)) {
      push(s)
      for (const a of aliasesOf(s)) push(a)
    }

    const suffixes =
      style.bold && style.italic
        ? ['bolditalic', 'bi', 'bold italic', 'w7', 'w6']
        : style.bold
          ? ['bold', 'bd', 'b', 'w7', 'w6']
          : style.italic
            ? ['italic', 'it', 'i', 'oblique']
            : ['', 'regular', 'w4', 'w3']
    const origKey = norm(style.fontFamily)

    const reqWeight = weightTargetOf(style.fontFamily)

    const wReq = /w([0-9])$/.exec(origKey)?.[1]
    if (wReq) suffixes.unshift(`w${wReq}`)

    const faceMatches = (font: OpentypeFontLike): boolean => {
      const w = (font as { tables?: { os2?: { usWeightClass?: number } } }).tables?.os2
        ?.usWeightClass
      const ang = (font as { tables?: { post?: { italicAngle?: number } } }).tables?.post
        ?.italicAngle
      const isBold = typeof w === 'number' ? w >= 600 : false
      const isItalic = typeof ang === 'number' ? Math.abs(ang) > 0.01 : false
      return isBold === style.bold && isItalic === style.italic
    }
    const tryFamily = (family: string, strict = false) => {
      const base = norm(family)

      for (const suf of [...suffixes, '', 'regular']) {
        const path = this.index.get(base + norm(suf))
        if (!path) continue
        const hit = this.loadBest(path, base, style, origKey, reqWeight)
        if (hit && (!strict || faceMatches(hit.font)))
          return { ...hit, family: hit.family || family }
      }
      if (strict) return undefined
      const cloudPaths = this.cloud.get(base)
      if (cloudPaths) {
        const hit = this.loadBestCloud(cloudPaths, base, style, origKey, reqWeight)
        if (hit) return { ...hit, family: hit.family || family }
      }
      return undefined
    }
    const exact = tryFamily(candidates[0]!)
    if (exact) return exact

    const embedded = this.tryEmbedded(origKey, style)
    if (embedded) return embedded
    for (const strict of style.bold || style.italic ? [true, false] : [false])
      for (const family of candidates.slice(1, substituteStart)) {

        if (strict && SCRIPT_FALLBACK_KEYS.has(norm(family))) break
        const hit = tryFamily(family, strict)
        if (hit) return hit
      }

    let bestKey = ''
    for (const k of this.cloud.keys()) {
      if (origKey.startsWith(k) && k.length > bestKey.length) bestKey = k
    }
    if (bestKey) {
      const paths = this.cloud.get(bestKey)!
      if (paths.some((p) => this.facesOf(p).some((f) => f.famKeys.includes(origKey)))) {
        const hit = this.loadBestCloud(paths, origKey, style, origKey, reqWeight)
        if (hit) return { ...hit, family: hit.family || style.fontFamily }
      }
    }

    const stripped = baseFamilyOf(style.fontFamily)
    if (stripped) {
      for (const family of [stripped, ...aliasesOf(stripped)]) {
        const hit = tryFamily(family)
        if (hit) return hit
      }
    }
    for (const family of candidates.slice(substituteStart)) {
      const hit = tryFamily(family)
      if (hit) return { ...hit, substituted: true }
    }
    return undefined
  }
}

interface OpentypeGlyph {
  advanceWidth?: number
}

interface OpentypeRuntimeFont extends OpentypeFontLike {
  charToGlyph?(char: string): OpentypeGlyph
  getKerningValue?(left: unknown, right: unknown): number
  tables?: {
    fvar?: {
      axes?: Array<{ tag: string; minValue: number; maxValue: number; defaultValue: number }>
    }
    hvar?: unknown
  }
  variation?: {
    getTransform?(
      glyph: OpentypeGlyph,
      coords: Record<string, number>,
    ): { advanceWidth?: number } | undefined
  }
}

function wrapSafeAdvance(font: OpentypeFontLike): OpentypeFontLike {
  const f = font as OpentypeRuntimeFont
  if (typeof f.charToGlyph !== 'function') return font
  return {
    unitsPerEm: font.unitsPerEm,
    ascender: font.ascender,
    descender: font.descender,
    ...(font.charToGlyphIndex
      ? { charToGlyphIndex: (ch: string) => font.charToGlyphIndex!(ch) }
      : {}),
    getAdvanceWidth(text: string, fontSize: number, options?: { kerning?: boolean }): number {
      const kern = options?.kerning !== false
      let units = 0
      let prev: unknown = null
      for (const ch of text) {
        const glyph = f.charToGlyph!(ch)
        units += glyph?.advanceWidth ?? 0
        if (kern && prev && typeof f.getKerningValue === 'function') {
          try {
            units += f.getKerningValue(prev, glyph) || 0
          } catch {

          }
        }
        prev = glyph
      }
      return (units / font.unitsPerEm) * fontSize
    },
  }
}

function isVariableFont(font: OpentypeFontLike): boolean {
  const f = font as OpentypeRuntimeFont
  return !!f.tables?.fvar?.axes?.some((a) => a.tag === 'wght')
}

function instantiateWeight(font: OpentypeFontLike, bold: boolean): OpentypeFontLike {
  const f = font as OpentypeRuntimeFont
  const wghtAxis = f.tables?.fvar?.axes?.find((a) => a.tag === 'wght')
  if (
    !wghtAxis ||
    typeof f.variation?.getTransform !== 'function' ||
    !f.tables?.hvar ||
    typeof f.charToGlyph !== 'function' ||
    typeof f.charToGlyphIndex !== 'function'
  ) {
    return font
  }
  const target = Math.min(Math.max(bold ? 700 : 400, wghtAxis.minValue), wghtAxis.maxValue)
  if (target === wghtAxis.defaultValue) return font
  const coords = { wght: target }

  const advCache = new Map<number, number>()
  return {
    unitsPerEm: font.unitsPerEm,
    ascender: font.ascender,
    descender: font.descender,
    ...(font.charToGlyphIndex
      ? { charToGlyphIndex: (ch: string) => font.charToGlyphIndex!(ch) }
      : {}),
    getAdvanceWidth(text: string, fontSize: number): number {
      let units = 0
      for (const ch of text) {
        const gid = f.charToGlyphIndex!(ch)
        let adv = advCache.get(gid)
        if (adv == null) {
          const glyph = f.charToGlyph!(ch)
          try {
            adv = f.variation!.getTransform!(glyph, coords)?.advanceWidth ?? glyph.advanceWidth ?? 0
          } catch {
            adv = glyph.advanceWidth ?? 0
          }
          advCache.set(gid, adv)
        }
        units += adv
      }
      return (units / font.unitsPerEm) * fontSize
    },
  }
}

export interface PrivateFontFaceInfo {
  id: string
  family: string
  bold: boolean
  italic: boolean
}

const privateFaces = new Map<
  string,
  { family: string; bold: boolean; italic: boolean; path: string; offset: number }
>()

export function listPrivateFontFaces(): PrivateFontFaceInfo[] {
  return [...privateFaces.entries()].map(([id, f]) => ({
    id,
    family: f.family,
    bold: f.bold,
    italic: f.italic,
  }))
}

export function getPrivateFontData(id: string): ArrayBuffer | null {
  const f = privateFaces.get(id)
  if (!f) return null
  try {
    return extractFace(readFileSync(f.path), f.offset)
  } catch {
    return null
  }
}

let sharedRegistry: FontRegistry | null = null
function getRegistry(): FontRegistry {
  return (sharedRegistry ??= new FontRegistry())
}
export function resetFontRegistry(): void {
  sharedRegistry = null
}

export function familyAvailable(family: string): boolean {
  const hit = getRegistry().resolve({
    fontFamily: family,
    fontSizePx: 100,
    bold: false,
    italic: false,
  })
  return !!hit && !hit.substituted
}

export interface FontGlyphCoverageRun {
  fontFamily: string
  text: string
  bold?: boolean
  italic?: boolean
}

export interface FontGlyphCoverageIssue {
  fontFamily: string
  resolvedFamily?: string
  bold: boolean
  italic: boolean
  codePoint?: number
  character?: string
  reason:
    | 'font-unavailable'
    | 'font-substituted'
    | 'font-unreadable'
    | 'glyph-lookup-unavailable'
    | 'glyph-lookup-failed'
    | 'missing-glyph'
    | 'invalid-run'
    | 'input-limit'
}

export interface FontGlyphCoverageFace {
  requestedFamily: string
  resolvedFamily: string
  bold: boolean
  italic: boolean
  substituted: boolean
  resolution: 'exact' | 'alias' | 'substitution'
  fontHash: string
  faceOffset: number
}

export interface FontGlyphCoverageReport {
  status: 'passed' | 'failed' | 'not-run'

  complete: boolean
  missing: FontGlyphCoverageIssue[]
  missingCount: number
  diagnosticsTruncated: boolean
  faces: FontGlyphCoverageFace[]
  checkedCodePoints: number
  skippedCodePoints: number
  fontManifestHash: string
}

export function checkFontGlyphCoverage(
  runs: readonly FontGlyphCoverageRun[],
): FontGlyphCoverageReport {
  const issues: FontGlyphCoverageIssue[] = []
  const issueKeys = new Set<string>()
  const faces = new Map<string, FontGlyphCoverageFace>()
  const unresolved = new Set<string>()
  const files = new Map<string, { bytes: Buffer; hash: string } | null>()
  const parsedFaces = new Map<string, OpentypeFontLike | null>()
  const glyphs = new Map<string, Map<string, number | null>>()
  let unavailable = false
  let failed = false
  let checkedCodePoints = 0
  let skippedCodePoints = 0
  const addIssue = (issue: FontGlyphCoverageIssue, verifiedFailure: boolean) => {
    if (verifiedFailure) failed = true
    else unavailable = true
    const key = JSON.stringify(issue)
    if (issueKeys.has(key)) return
    issueKeys.add(key)

    if (issues.length < 4096) issues.push(issue)
    if (issue.codePoint === undefined) unresolved.add(key)
  }
  const visibleCodePoint = (char: string) =>
    // eslint-disable-next-line no-misleading-character-class -- Match individual variation selectors, not grapheme clusters.
    !/^[\p{White_Space}\p{Cc}\u200c-\u200f\u202a-\u202e\u2066-\u2069\u{fe00}-\u{fe0f}\u{e0100}-\u{e01ef}\ufeff]$/u.test(
      char,
    )
  if (
    !Array.isArray(runs) ||
    runs.length > 20000 ||
    runs.some(
      (run) =>
        !run ||
        typeof run.fontFamily !== 'string' ||
        !run.fontFamily.trim() ||
        run.fontFamily.length > 512 ||
        typeof run.text !== 'string' ||
        (run.bold !== undefined && typeof run.bold !== 'boolean') ||
        (run.italic !== undefined && typeof run.italic !== 'boolean'),
    )
  ) {
    addIssue({ fontFamily: '', bold: false, italic: false, reason: 'invalid-run' }, false)
  } else if (runs.reduce((size, run) => size + run.text.length, 0) > 2_000_000) {
    addIssue({ fontFamily: '', bold: false, italic: false, reason: 'input-limit' }, false)
  } else {
    const registry = getRegistry()
    for (const run of runs) {
      const style: RunStyle = {
        fontFamily: run.fontFamily,
        fontSizePx: 100,
        bold: run.bold === true,
        italic: run.italic === true,
      }
      const visible = new Set<string>()
      for (const char of run.text) {
        if (visibleCodePoint(char)) visible.add(char)
        else skippedCodePoints++
      }
      if (!visible.size) continue
      const base = { fontFamily: run.fontFamily, bold: style.bold, italic: style.italic }
      let hit: ReturnType<FontRegistry['resolve']>
      try {
        hit = registry.resolve(style)
      } catch {
        hit = undefined
      }
      if (!hit) {
        addIssue({ ...base, reason: 'font-unavailable' }, false)
        continue
      }
      let withFamily = { ...base, resolvedFamily: hit.family }
      if (hit.substituted) addIssue({ ...withFamily, reason: 'font-substituted' }, true)
      if (typeof hit.font.charToGlyphIndex !== 'function') {
        addIssue({ ...withFamily, reason: 'glyph-lookup-unavailable' }, false)
        continue
      }
      if (!files.has(hit.path)) {
        try {
          const bytes = readFileSync(hit.path)
          files.set(hit.path, {
            bytes,
            hash: createHash('sha256').update(bytes).digest('hex'),
          })
        } catch {
          files.set(hit.path, null)
        }
      }
      const file = files.get(hit.path)
      if (!file) {
        addIssue({ ...withFamily, reason: 'font-unreadable' }, false)
        continue
      }
      try {
        const actualFamily = readFaceDir(file.bytes).find(
          (face) => face.offset === hit!.offset,
        )?.display
        if (actualFamily && norm(actualFamily) !== norm(hit.family)) {

          hit = { ...hit, family: actualFamily, substituted: true }
          withFamily = { ...base, resolvedFamily: actualFamily }
          addIssue({ ...withFamily, reason: 'font-substituted' }, true)
        }
      } catch {
        addIssue({ ...withFamily, reason: 'font-unreadable' }, false)
        continue
      }
      const faceKey = `${file.hash}:${hit.offset}`

      if (!parsedFaces.has(faceKey)) {
        let font: OpentypeFontLike | null
        try {
          try {
            font = opentype.parse(extractFace(file.bytes, hit.offset, undefined, true), {
              lowMemory: true,
            }) as unknown as OpentypeFontLike
          } catch {
            font = opentype.parse(extractFace(file.bytes, hit.offset, LAYOUT_TABLES, true), {
              lowMemory: true,
            }) as unknown as OpentypeFontLike
          }
        } catch {
          font = null
        }
        parsedFaces.set(faceKey, font)
      }
      const font = parsedFaces.get(faceKey)
      const face: FontGlyphCoverageFace = {
        requestedFamily: run.fontFamily,
        resolvedFamily: hit.family,
        bold: style.bold,
        italic: style.italic,
        substituted: hit.substituted === true,
        resolution: hit.substituted
          ? 'substitution'
          : norm(run.fontFamily) === norm(hit.family)
            ? 'exact'
            : 'alias',
        fontHash: file.hash,
        faceOffset: hit.offset,
      }
      faces.set(JSON.stringify(face), face)
      if (!font || typeof font.charToGlyphIndex !== 'function') {
        addIssue({ ...withFamily, reason: 'glyph-lookup-unavailable' }, false)
        continue
      }
      const lookups = glyphs.get(faceKey) ?? new Map<string, number | null>()
      glyphs.set(faceKey, lookups)
      for (const char of visible) {
        if (!lookups.has(char)) {
          try {
            const index = font.charToGlyphIndex(char)
            lookups.set(char, Number.isSafeInteger(index) && index >= 0 ? index : null)
          } catch {
            lookups.set(char, null)
          }
        }
        const index = lookups.get(char)
        const codePoint = char.codePointAt(0)!
        if (index === null || index === undefined) {
          addIssue(
            { ...withFamily, codePoint, character: char, reason: 'glyph-lookup-failed' },
            false,
          )
        } else {
          checkedCodePoints++
          if (index === 0)
            addIssue({ ...withFamily, codePoint, character: char, reason: 'missing-glyph' }, true)
        }
      }
    }
  }
  const orderedFaces = [...faces.values()].sort((a, b) =>
    JSON.stringify(a).localeCompare(JSON.stringify(b)),
  )
  return {
    status: failed ? 'failed' : unavailable ? 'not-run' : 'passed',
    complete: !unavailable,
    missing: issues,
    missingCount: issueKeys.size,
    diagnosticsTruncated: issueKeys.size > issues.length,
    faces: orderedFaces,
    checkedCodePoints,
    skippedCodePoints,
    fontManifestHash: createHash('sha256')
      .update(
        JSON.stringify({
          checker: 'glyph-coverage/1',
          faces: orderedFaces,
          unresolved: [...unresolved].sort(),
        }),
      )
      .digest('hex'),
  }
}

export function fontFileFamilies(path: string): string[] {
  try {
    const faces = readFaceDir(readFileSync(path))
    return [...new Set(faces.map((f) => f.display).filter(Boolean))]
  } catch {
    return []
  }
}

export function createSystemFontMetrics(): FontMetricsProvider {
  initShapedMetrics()
  const registry = getRegistry()
  const cache = new Map<
    string,
    | {
        font: OpentypeFontLike
        family: string
        substituted?: boolean
        gtruth?: boolean
        path: string
        offset: number
      }
    | undefined
  >()
  const resolveEntry = (
    style: RunStyle,
  ):
    | {
        font: OpentypeFontLike
        family: string
        substituted?: boolean
        gtruth?: boolean
        path: string
        offset: number
      }
    | undefined => {
    const key = `${style.fontFamily}|${style.bold ? 1 : 0}${style.italic ? 1 : 0}|${style.substScript ?? ''}|${style.latinOnly ? 'L' : ''}`
    if (cache.has(key)) return cache.get(key)
    const raw = registry.resolve(style)
    let entry:
      | {
          font: OpentypeFontLike
          family: string
          substituted?: boolean

          gtruth?: boolean
          path: string
          offset: number
        }
      | undefined

    const wReq = /w([0-9])$/.exec(norm(style.fontFamily))?.[1]
    if (raw && !registry.isPrivate(raw.path) && wReq) {
      if (!norm(raw.family).endsWith(`w${wReq}`)) raw.family = `${raw.family} W${wReq}`
      privateFaces.set(`${raw.family}|${style.bold ? 1 : 0}${style.italic ? 1 : 0}`, {
        family: raw.family,
        bold: style.bold,
        italic: style.italic,
        path: raw.path,
        offset: raw.offset,
      })
    }

    const weightTarget = wReq ? undefined : weightTargetOf(style.fontFamily)
    if (raw && !raw.substituted && weightTarget != null) {
      const os2W = (raw.font as { tables?: { os2?: { usWeightClass?: number } } }).tables?.os2
        ?.usWeightClass

      const isRequestedName = norm(raw.family) === norm(style.fontFamily)
      const weightMatch =
        typeof os2W === 'number' &&
        (weightTarget === 400 ? os2W === 400 : os2W !== 400 && Math.abs(os2W - weightTarget) <= 100)
      if (!isRequestedName && weightMatch) raw.family = style.fontFamily.trim()
      if (!registry.isPrivate(raw.path) && (isRequestedName || weightMatch)) {
        privateFaces.set(`${raw.family}|${style.bold ? 1 : 0}${style.italic ? 1 : 0}`, {
          family: raw.family,
          bold: style.bold,
          italic: style.italic,
          path: raw.path,
          offset: raw.offset,
        })
      }
    }
    if (raw && registry.isPrivate(raw.path)) {

      const base =
        style.bold || style.italic
          ? registry.resolve({ ...style, bold: false, italic: false })
          : undefined

      const os2Weight = (raw.font as { tables?: { os2?: { usWeightClass?: number } } }).tables?.os2
        ?.usWeightClass
      const italicAngle = (raw.font as { tables?: { post?: { italicAngle?: number } } }).tables
        ?.post?.italicAngle
      const faceMatchesRequest =
        typeof os2Weight === 'number' &&
        os2Weight >= 600 === style.bold &&
        (typeof italicAngle === 'number' ? Math.abs(italicAngle) > 0.01 : false) === style.italic
      if (!base || base.path !== raw.path || base.offset !== raw.offset || faceMatchesRequest) {
        privateFaces.set(`${raw.family}|${style.bold ? 1 : 0}${style.italic ? 1 : 0}`, {
          family: raw.family,
          bold: style.bold,
          italic: style.italic,
          path: raw.path,
          offset: raw.offset,
        })
      } else {

        privateFaces.set(`${base.family}|00`, {
          family: base.family,
          bold: false,
          italic: false,
          path: base.path,
          offset: base.offset,
        })
      }
    }
    if (raw) {
      const inst = instantiateWeight(raw.font, style.bold)

      let font = inst === raw.font ? wrapSafeAdvance(raw.font) : inst

      const hheaGap = (raw.font as { tables?: { hhea?: { lineGap?: number } } }).tables?.hhea
        ?.lineGap
      if (typeof hheaGap === 'number' && hheaGap > 0) font = { ...font, lineGap: hheaGap }

      if (raw.family.toLowerCase().startsWith('carlito')) {
        const os2 = (
          raw.font as { tables?: { os2?: { usWinAscent?: number; usWinDescent?: number } } }
        ).tables?.os2
        if (os2?.usWinAscent && os2.usWinDescent != null) {

          font = {
            ...font,
            ascender: os2.usWinAscent,
            descender: -Math.abs(os2.usWinDescent),
            lineGap: 0,
          }
        }
      }
      entry = {
        font,
        family: raw.family,
        ...(registry.isPrivate(raw.path) || isVariableFont(raw.font) ? { gtruth: true } : {}),
        path: raw.path,
        offset: raw.offset,
        ...(raw.substituted ? { substituted: true } : {}),
      }
    }
    cache.set(key, entry)
    return entry
  }
  const inner = new OpentypeMetrics((style) => resolveEntry(style)?.font, new HeuristicMetrics())

  const scriptFallbackFor = (
    text: string,
    e: { font: OpentypeFontLike } | undefined,
    style: RunStyle,
  ): string | undefined => {
    const lacks = (probe: string) => !e || e.font.charToGlyphIndex?.(probe) === 0
    if (style.substScript === 'ko' && /[가-힣]/.test(text) && lacks('가')) return 'Malgun Gothic'
    if (style.substScript === 'ja' && /[぀-ヿ]/.test(text) && lacks('あ')) return 'Yu Gothic'

    if (SYMBOL_BULLET_GLYPH_RE.test(text) && lacks(text[0]!)) {
      const arial = resolveEntry({ ...style, fontFamily: 'Arial' })
      if (arial && !arial.substituted && arial.font.charToGlyphIndex?.(text[0]!)) return 'Arial'
    }
    return undefined
  }
  const withFallback = (style: RunStyle, family: string): RunStyle => {
    const next = { ...style, fontFamily: family }
    delete next.substScript
    return next
  }

  const prefFaceFor = (style: RunStyle, text: string): ShapedPrefFace | undefined => {
    if (!complexScriptOf(text)) return undefined
    const e = resolveEntry(style)
    if (!e || e.substituted) return undefined
    const { family, path, offset } = e
    return {
      family,
      bytes: () => {
        try {
          return extractFace(readFileSync(path), offset)
        } catch {
          return null
        }
      },
    }
  }
  const provider: FontMetricsProvider = {
    metrics: (style) => inner.metrics(style),

    measure: (text, style) => {
      const shaped = shapedMeasure(
        text,
        style.fontSizePx,
        style.bold,
        style.italic,
        prefFaceFor(style, text),
      )
      if (shaped != null) return shaped

      const e = resolveEntry(style)
      const fb = scriptFallbackFor(text, e, style)
      if (fb) return provider.measure(text, withFallback(style, fb))
      if (e?.gtruth) {
        const gt = gtMeasure(text, e.family, style.fontSizePx, style.bold, style.italic)
        if (gt != null) return gt
      }
      return inner.measure(text, style)
    },

    displayFamily: (style, text) => {
      const fb = text != null ? scriptFallbackFor(text, resolveEntry(style), style) : undefined
      if (fb) return resolveEntry(withFallback(style, fb))?.family ?? fb
      return (
        (text != null
          ? shapedFamily(text, prefFaceFor(style, text), style.bold, style.italic)
          : null) ??
        resolveEntry(style)?.family ??
        style.fontFamily
      )
    },
    substituted: (style) => resolveEntry(style)?.substituted === true,
  }
  return provider
}
