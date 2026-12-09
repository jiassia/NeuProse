import { loadElectronAiSettings } from '../../../../packages/electron-utils/src/ai-settings-main'
import { writeGeneratedOutput } from './export-output'
import { assertSavedMarkdownHash, MarkdownSaveConflict } from './save-conflict'
import { RendererSaveQueue } from '../../../../packages/electron-utils/src/renderer-save-queue'
import { grantInlineCompletion } from '../../../../packages/electron-utils/src/inline-completion-main'
import { existsSync } from 'node:fs'
import { createHash, randomUUID } from 'node:crypto'
import { readFile, writeFile } from 'node:fs/promises'
import { basename, dirname, extname, join, relative, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { registerAgentWorkspaceIpc, fenceAgentWorkspaceAuthority, requireAgentWorkspaceFence } from '../../../../packages/electron-utils/src/agent-workspace-main'
import {
  BrowserWindow,
  WebContentsView,
  app,
  dialog,
  ipcMain,
  net,
  protocol,
  shell,
} from 'electron'
import type { WebContents } from 'electron'
import {
  MAX_REMOTE_IMAGE_BYTES,
  configuredDefaultSaveDir,
  fetchRemoteImage,
  readBodyCapped,
  saveImageFromUrl,
  contextMenuLabels,
  installContextMenu,
  installNavigationGuard,
  isHeadlessMode,
  safeExternalUrl,
  showOpenDialogWithMemory,
  showSaveDialogWithMemory,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
} from '@neuprose/electron-utils'
import { createI18n, getUiLang } from '@neuprose/i18n'
import { generateImageTool, documentMediaRoots } from '@neuprose/ai-search'
import { checkMarkdownResourcePaths } from './resource-check'
import { ImageExportSessions } from './image-export'
import { printMarkdownPdf } from './print-pdf'
import { atomicWriteFile } from './atomic-write'
import { prepareMarkdownNativeSave } from './agent-native-save'
import type { AgentNativeSaveCapture } from '../../../../packages/electron-utils/src/agent-workspace-save-wire'
import {
  prepareNativeSaveIdentity,
  reserveNativeDocumentSave,
  type PreparedAgentNativeSave,
} from '../../../../packages/electron-utils/src/agent-native-save-main'
import {
  createDocumentDiskWatcher,
  type DocumentDiskWatcher,
} from '@neuprose/electron-utils/disk-watch'
import {
  copyImageIntoOwnedAssets,
  discardPendingOwnedAssets,
  extractMarkdownImageSources,
  isInDocDir,
  pendingOwnedAssetsForDocument,
  prepareAssetsForSaveAs,
  reconcileOwnedAssets,
  renameOwnedAssetDocument,
  resolveSafeRelativeImagePath,
  resolveSafeVaultImagePath,
  resolveSourcePendingAfterSaveAs,
  rollbackPreparedSaveAsAssets,
  writeImageIntoOwnedAssets,
} from './asset-lifecycle'
import { createMarkdownConversionSession, writeMarkdownConversion } from './conversion-lifecycle'
import { normalizeMarkdownTheme, type MarkdownTheme } from '../shared/markdown-theme'
import { MARKDOWN_CHANNELS, MAX_PASTED_IMAGE_BYTES } from '../shared/ipc'
import type {
  ImageHostConfig,
  WikiBacklink,
  WikiCreateNoteRequest,
  WikiCreateNoteResult,
  WikiGraph,
  WikiHeadEntry,
  WikiHeadsRequest,
  WikiLinkResolveRequest,
  WikiLinkResolved,
  WikiNoteEntry,
} from '../shared/ipc'
import { nodeFs, resolveWikiLinks } from './wiki-resolve'
import { listWikiNotes } from './wiki-notes'
import { createWikiNote } from './wiki-create'
import { wikiHeads } from './wiki-heads'
import { nodeVaultFs, warmWikiIndex, wikiBacklinks, wikiGraph, wikiTags } from './wiki-index'
import { rememberWikiFragment, takeWikiFragment } from './wiki-fragment'
import { isImageHostUsable, normalizeImageHostConfig, uploadImageToHost } from './image-host'
import {
  EXPORT_IMAGE_EXTS,
  EXPORT_IMAGE_MIME_BY_EXT,
  remoteExportImageMime,
} from '../shared/export-image-mime'
import type {
  ExportDocxRequest,
  ExportFormat,
  ExportPdfRequest,
  ImageExportPreparation,
  ExportResult,
  ImageData,
  SaveMarkdownRequest,
  SaveMarkdownResult,
  SaveMode,
} from '../shared/ipc'

const tDlg = createI18n({
  zh: {
    exportTargetOpen: '导出目标已在 NeuProse 中打开。请先关闭它，或另存为其他文件名。',
    dlgSaveTitle: '保存 Markdown 文档',
    filterMarkdown: '文本文件 (Markdown, TXT, JSON)',
    dlgPickImage: '选择图片',
    dlgSaveImage: '保存图片',
    filterImages: '图片',
    untitledFile: '未命名文档',
    closeUnsavedMsg: '此文档有未保存的更改。',
    closeUnsavedDetail: '关闭前是否保存？',
    btnSave: '保存',
    btnDontSave: '不保存',
    btnCancel: '取消',
  },
  en: {
    exportTargetOpen: 'The export target is open in NeuProse. Close it or choose a different file name.',
    dlgSaveTitle: 'Save Markdown Document',
    filterMarkdown: 'Text Files (Markdown, TXT, JSON)',
    dlgPickImage: 'Choose an Image',
    dlgSaveImage: 'Save Image',
    filterImages: 'Images',
    untitledFile: 'Untitled',
    closeUnsavedMsg: 'This document has unsaved changes.',
    closeUnsavedDetail: 'Do you want to save them before closing?',
    btnSave: 'Save',
    btnDontSave: "Don't Save",
    btnCancel: 'Cancel',
  },
  vi: {
    exportTargetOpen: 'Tệp xuất đang mở trong NeuProse. Hãy đóng tệp hoặc chọn tên khác.',
    dlgSaveTitle: 'Lưu tài liệu Markdown',
    filterMarkdown: 'Tệp văn bản (Markdown, TXT, JSON)',
    dlgPickImage: 'Chọn một hình ảnh',
    dlgSaveImage: 'Lưu hình ảnh',
    filterImages: 'Hình ảnh',
    untitledFile: 'Không có tiêu đề',
    closeUnsavedMsg: 'Tài liệu này có những thay đổi chưa được lưu.',
    closeUnsavedDetail: 'Bạn có muốn lưu các thay đổi trước khi đóng không?',
    btnSave: 'Lưu',
    btnDontSave: 'Không lưu',
    btnCancel: 'Hủy',
  },
  tr: {
    exportTargetOpen: 'Hedef dosya NeuProse içinde açık. Dosyayı kapatın veya başka bir ad seçin.',
    dlgSaveTitle: 'Markdown belgesini kaydet',
    filterMarkdown: 'Metin dosyaları (Markdown, TXT, JSON)',
    dlgPickImage: 'Bir görsel seçin',
    dlgSaveImage: 'Görseli kaydet',
    filterImages: 'Görseller',
    untitledFile: 'Adsız',
    closeUnsavedMsg: 'Bu belge kaydedilmemiş değişiklikler içeriyor.',
    closeUnsavedDetail: 'Kapatmadan önce değişiklikleri kaydetmek istiyor musunuz?',
    btnSave: 'Kaydet',
    btnDontSave: 'Kaydetme',
    btnCancel: 'İptal',
  },
  ja: {
    exportTargetOpen: '出力先のファイルは NeuProse で開いています。閉じるか、別の名前を選んでください。',
    dlgSaveTitle: 'Markdown ドキュメントを保存',
    filterMarkdown: 'テキストファイル (Markdown, TXT, JSON)',
    dlgPickImage: '画像を選択',
    dlgSaveImage: '画像を保存',
    filterImages: '画像',
    untitledFile: '無題',
    closeUnsavedMsg: 'このドキュメントに未保存の変更があります。',
    closeUnsavedDetail: '閉じる前に保存しますか？',
    btnSave: '保存',
    btnDontSave: '保存しない',
    btnCancel: 'キャンセル',
  },
  ko: {
    exportTargetOpen: '내보낼 파일이 NeuProse에 열려 있습니다. 파일을 닫거나 다른 이름을 선택하세요.',
    dlgSaveTitle: 'Markdown 문서 저장',
    filterMarkdown: '텍스트 파일 (Markdown, TXT, JSON)',
    dlgPickImage: '이미지 선택',
    dlgSaveImage: '이미지 저장',
    filterImages: '이미지',
    untitledFile: '제목 없음',
    closeUnsavedMsg: '이 문서에 저장하지 않은 변경 사항이 있습니다.',
    closeUnsavedDetail: '닫기 전에 저장하시겠습니까?',
    btnSave: '저장',
    btnDontSave: '저장 안 함',
    btnCancel: '취소',
  },
  fr: {
    exportTargetOpen: 'Le fichier de destination est ouvert dans NeuProse. Fermez-le ou choisissez un autre nom.',
    dlgSaveTitle: 'Enregistrer le document Markdown',
    filterMarkdown: 'Fichiers texte (Markdown, TXT, JSON)',
    dlgPickImage: 'Choisir une image',
    dlgSaveImage: "Enregistrer l'image",
    filterImages: 'Images',
    untitledFile: 'Sans titre',
    closeUnsavedMsg: 'Ce document contient des modifications non enregistrées.',
    closeUnsavedDetail: 'Voulez-vous les enregistrer avant de fermer ?',
    btnSave: 'Enregistrer',
    btnDontSave: 'Ne pas enregistrer',
    btnCancel: 'Annuler',
  },
  de: {
    exportTargetOpen: 'Die Zieldatei ist in NeuProse geöffnet. Schließen Sie sie oder wählen Sie einen anderen Dateinamen.',
    dlgSaveTitle: 'Markdown-Dokument speichern',
    filterMarkdown: 'Textdateien (Markdown, TXT, JSON)',
    dlgPickImage: 'Bild auswählen',
    dlgSaveImage: 'Bild speichern',
    filterImages: 'Bilder',
    untitledFile: 'Unbenannt',
    closeUnsavedMsg: 'Dieses Dokument enthält ungespeicherte Änderungen.',
    closeUnsavedDetail: 'Vor dem Schließen speichern?',
    btnSave: 'Speichern',
    btnDontSave: 'Nicht speichern',
    btnCancel: 'Abbrechen',
  },
  es: {
    exportTargetOpen: 'El archivo de destino está abierto en NeuProse. Ciérrelo o elija otro nombre.',
    dlgSaveTitle: 'Guardar documento Markdown',
    filterMarkdown: 'Archivos de texto (Markdown, TXT, JSON)',
    dlgPickImage: 'Elegir imagen',
    dlgSaveImage: 'Guardar imagen',
    filterImages: 'Imágenes',
    untitledFile: 'Sin título',
    closeUnsavedMsg: 'Este documento tiene cambios sin guardar.',
    closeUnsavedDetail: '¿Quieres guardarlos antes de cerrar?',
    btnSave: 'Guardar',
    btnDontSave: 'No guardar',
    btnCancel: 'Cancelar',
  },
  th: {
    exportTargetOpen: 'ไฟล์ปลายทางเปิดอยู่ใน NeuProse โปรดปิดไฟล์หรือเลือกชื่ออื่น',
    dlgSaveTitle: 'บันทึกเอกสาร Markdown',
    filterMarkdown: 'ไฟล์ข้อความ (Markdown, TXT, JSON)',
    dlgPickImage: 'เลือกรูปภาพ',
    dlgSaveImage: 'บันทึกรูปภาพ',
    filterImages: 'รูปภาพ',
    untitledFile: 'ไม่มีชื่อ',
    closeUnsavedMsg: 'เอกสารนี้มีการเปลี่ยนแปลงที่ยังไม่ได้บันทึก',
    closeUnsavedDetail: 'ต้องการบันทึกก่อนปิดหรือไม่?',
    btnSave: 'บันทึก',
    btnDontSave: 'ไม่บันทึก',
    btnCancel: 'ยกเลิก',
  },
  id: {
    exportTargetOpen: 'Berkas tujuan terbuka di NeuProse. Tutup berkas atau pilih nama lain.',
    dlgSaveTitle: 'Simpan dokumen Markdown',
    filterMarkdown: 'File teks (Markdown, TXT, JSON)',
    dlgPickImage: 'Pilih gambar',
    dlgSaveImage: 'Simpan Gambar',
    filterImages: 'Gambar',
    untitledFile: 'Tanpa judul',
    closeUnsavedMsg: 'Dokumen ini memiliki perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  ru: {
    exportTargetOpen: 'Целевой файл открыт в NeuProse. Закройте его или выберите другое имя.',
    dlgSaveTitle: 'Сохранить документ Markdown',
    filterMarkdown: 'Текстовые файлы (Markdown, TXT, JSON)',
    dlgPickImage: 'Выберите изображение',
    dlgSaveImage: 'Сохранить изображение',
    filterImages: 'Изображения',
    untitledFile: 'Без названия',
    closeUnsavedMsg: 'В этом документе есть несохранённые изменения.',
    closeUnsavedDetail: 'Сохранить их перед закрытием?',
    btnSave: 'Сохранить',
    btnDontSave: 'Не сохранять',
    btnCancel: 'Отмена',
  },
  ar: {
    exportTargetOpen: 'ملف التصدير مفتوح في NeuProse. أغلقه أو اختر اسمًا آخر.',
    dlgSaveTitle: 'حفظ مستند Markdown',
    filterMarkdown: 'ملفات نصية (Markdown, TXT, JSON)',
    dlgPickImage: 'اختر صورة',
    dlgSaveImage: 'حفظ الصورة',
    filterImages: 'صور',
    untitledFile: 'بدون عنوان',
    closeUnsavedMsg: 'يحتوي هذا المستند على تغييرات غير محفوظة.',
    closeUnsavedDetail: 'هل تريد حفظها قبل الإغلاق؟',
    btnSave: 'حفظ',
    btnDontSave: 'عدم الحفظ',
    btnCancel: 'إلغاء',
  },
  pt: {
    exportTargetOpen: 'O arquivo de destino está aberto no NeuProse. Feche-o ou escolha outro nome.',
    dlgSaveTitle: 'Salvar documento Markdown',
    filterMarkdown: 'Arquivos de texto (Markdown, TXT, JSON)',
    dlgPickImage: 'Escolher imagem',
    dlgSaveImage: 'Salvar imagem',
    filterImages: 'Imagens',
    untitledFile: 'Sem título',
    closeUnsavedMsg: 'Este documento tem alterações não salvas.',
    closeUnsavedDetail: 'Deseja salvá-las antes de fechar?',
    btnSave: 'Salvar',
    btnDontSave: 'Não Salvar',
    btnCancel: 'Cancelar',
  },
  it: {
    exportTargetOpen: 'Il file di destinazione è aperto in NeuProse. Chiudilo o scegli un altro nome.',
    dlgSaveTitle: 'Salva documento Markdown',
    filterMarkdown: 'File di testo (Markdown, TXT, JSON)',
    dlgPickImage: 'Scegli immagine',
    dlgSaveImage: 'Salva immagine',
    filterImages: 'Immagini',
    untitledFile: 'Senza titolo',
    closeUnsavedMsg: 'Questo documento contiene modifiche non salvate.',
    closeUnsavedDetail: 'Vuoi salvarle prima di chiudere?',
    btnSave: 'Salva',
    btnDontSave: 'Non salvare',
    btnCancel: 'Annulla',
  },
  pl: {
    exportTargetOpen: 'Plik docelowy jest otwarty w NeuProse. Zamknij go lub wybierz inną nazwę.',
    dlgSaveTitle: 'Zapisz dokument Markdown',
    filterMarkdown: 'Pliki tekstowe (Markdown, TXT, JSON)',
    dlgPickImage: 'Wybierz obraz',
    dlgSaveImage: 'Zapisz obraz',
    filterImages: 'Obrazy',
    untitledFile: 'Bez tytułu',
    closeUnsavedMsg: 'Ten dokument ma niezapisane zmiany.',
    closeUnsavedDetail: 'Czy zapisać je przed zamknięciem?',
    btnSave: 'Zapisz',
    btnDontSave: 'Nie zapisuj',
    btnCancel: 'Anuluj',
  },
  cs: {
    exportTargetOpen: 'Cílový soubor je otevřen v NeuProse. Zavřete jej nebo zvolte jiný název.',
    dlgSaveTitle: 'Uložit dokument Markdown',
    filterMarkdown: 'Textové soubory (Markdown, TXT, JSON)',
    dlgPickImage: 'Vyberte obrázek',
    dlgSaveImage: 'Uložit obrázek',
    filterImages: 'Obrázky',
    untitledFile: 'Bez názvu',
    closeUnsavedMsg: 'Tento dokument má neuložené změny.',
    closeUnsavedDetail: 'Chcete je před zavřením uložit?',
    btnSave: 'Uložit',
    btnDontSave: 'Neukládat',
    btnCancel: 'Zrušit',
  },
  nl: {
    exportTargetOpen: 'Het doelbestand is geopend in NeuProse. Sluit het bestand of kies een andere naam.',
    dlgSaveTitle: 'Markdown-document opslaan',
    filterMarkdown: 'Tekstbestanden (Markdown, TXT, JSON)',
    dlgPickImage: 'Kies een afbeelding',
    dlgSaveImage: 'Afbeelding opslaan',
    filterImages: 'Afbeeldingen',
    untitledFile: 'Naamloos',
    closeUnsavedMsg: 'Dit document bevat niet-opgeslagen wijzigingen.',
    closeUnsavedDetail: 'Wilt u ze opslaan voordat u sluit?',
    btnSave: 'Opslaan',
    btnDontSave: 'Niet opslaan',
    btnCancel: 'Annuleren',
  },
  ms: {
    exportTargetOpen: 'Fail sasaran dibuka dalam NeuProse. Tutup fail atau pilih nama lain.',
    dlgSaveTitle: 'Simpan dokumen Markdown',
    filterMarkdown: 'Fail teks (Markdown, TXT, JSON)',
    dlgPickImage: 'Pilih imej',
    dlgSaveImage: 'Simpan Imej',
    filterImages: 'Imej',
    untitledFile: 'Tanpa tajuk',
    closeUnsavedMsg: 'Dokumen ini mempunyai perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  he: {
    exportTargetOpen: 'קובץ היעד פתוח ב־NeuProse. יש לסגור אותו או לבחור שם אחר.',
    dlgSaveTitle: 'שמירת מסמך Markdown',
    filterMarkdown: 'קובצי טקסט (Markdown, TXT, JSON)',
    dlgPickImage: 'בחרו תמונה',
    dlgSaveImage: 'שמור תמונה',
    filterImages: 'תמונות',
    untitledFile: 'ללא שם',
    closeUnsavedMsg: 'במסמך הזה יש שינויים שלא נשמרו.',
    closeUnsavedDetail: 'האם לשמור אותם לפני הסגירה?',
    btnSave: 'שמירה',
    btnDontSave: 'אל תשמור',
    btnCancel: 'ביטול',
  },
  hi: {
    exportTargetOpen: 'लक्ष्य फ़ाइल NeuProse में खुली है। इसे बंद करें या दूसरा नाम चुनें।',
    dlgSaveTitle: 'Markdown दस्तावेज़ सहेजें',
    filterMarkdown: 'पाठ फ़ाइलें (Markdown, TXT, JSON)',
    dlgPickImage: 'छवि चुनें',
    dlgSaveImage: 'छवि सहेजें',
    filterImages: 'छवियाँ',
    untitledFile: 'शीर्षकहीन',
    closeUnsavedMsg: 'इस दस्तावेज़ में सहेजे नहीं गए परिवर्तन हैं।',
    closeUnsavedDetail: 'क्या बंद करने से पहले उन्हें सहेजना चाहते हैं?',
    btnSave: 'सहेजें',
    btnDontSave: 'न सहेजें',
    btnCancel: 'रद्द करें',
  },
  'zh-TW': {
    exportTargetOpen: '匯出目標已在 NeuProse 中開啟。請先關閉它，或另存為其他檔名。',
    dlgSaveTitle: '儲存 Markdown 文件',
    filterMarkdown: '文字檔 (Markdown, TXT, JSON)',
    dlgPickImage: '選擇圖片',
    dlgSaveImage: '儲存圖片',
    filterImages: '圖片',
    untitledFile: '未命名文件',
    closeUnsavedMsg: '此文件有未儲存的變更。',
    closeUnsavedDetail: '關閉前是否儲存？',
    btnSave: '儲存',
    btnDontSave: '不儲存',
    btnCancel: '取消',
  },
})
type DlgKey =
  | 'exportTargetOpen'
  | 'dlgSaveTitle'
  | 'filterMarkdown'
  | 'dlgPickImage'
  | 'dlgSaveImage'
  | 'filterImages'
  | 'untitledFile'
  | 'closeUnsavedMsg'
  | 'closeUnsavedDetail'
  | 'btnSave'
  | 'btnDontSave'
  | 'btnCancel'
const tm = (key: DlgKey) => tDlg(getUiLang(), key)

interface RuntimePaths {
  preloadPath: string
  rendererUrl?: string
  rendererFile?: string

  openGeneratedPath?: (path: string) => boolean
  isGeneratedPathOpen?: (path: string) => boolean
}

let runtime: RuntimePaths = { preloadPath: '' }

export function configureMarkdownRuntime(paths: RuntimePaths): void {
  runtime = paths
}

function assertExportTargetClosed(path: string): void {
  if (runtime.isGeneratedPathOpen?.(path)) {
    throw new Error(tm('exportTargetOpen'))
  }
}

function openExportedPdf(path: string): void {

  if (isHeadlessMode()) return
  try {
    if (runtime.openGeneratedPath?.(path)) return
  } catch (err) {
    console.warn('[markdown] Failed to open exported PDF:', err)
  }
  shell.showItemInFolder(path)
}

const openPathByWc = new Map<number, string>()

const allowedByWc = new Map<number, Set<string>>()

const savePathByWc = new Map<number, string>()
const diskWatcherByWc = new Map<number, DocumentDiskWatcher>()
const diskHashByWc = new Map<number, { path: string; sha256: string }>()

const dirtyByWc = new Set<number>()
const closeSaveWaiters = new RendererSaveQueue()

const saveWaiters = new RendererSaveQueue()

const readTextWaiters = new Map<number, (result: { text: string } | { error: string }) => void>()

const readTextInFlight = new Map<number, Promise<string>>()
const vaultFs = nodeFs()

let fileSavedHook: ((wc: WebContents, path: string) => void) | null = null

export function setMarkdownFileSavedHook(hook: (wc: WebContents, path: string) => void): void {
  fileSavedHook = hook
}

let docxExportedHook: ((path: string) => void) | null = null

let conversionSessionPromise: Promise<string> | null = null

export function setMarkdownDocxExportedHook(hook: (path: string) => void): void {
  docxExportedHook = hook
}

function markdownConversionSession(): Promise<string> {
  conversionSessionPromise ??= createMarkdownConversionSession(
    join(app.getPath('userData'), 'markdown-conversions'),
  )
  return conversionSessionPromise
}

export function sendMarkdownExportRequest(contents: WebContents, format: ExportFormat): void {
  if (!contents.isDestroyed()) contents.send(MARKDOWN_CHANNELS.exportRequest, format)
}

export function sendMarkdownPrintRequest(contents: WebContents): void {
  if (!contents.isDestroyed()) contents.send(MARKDOWN_CHANNELS.printRequest)
}

export function markdownIsDirty(webContentsId: number): boolean {
  return dirtyByWc.has(webContentsId)
}

export function markdownFilePath(webContentsId: number): string | undefined {
  return savePathByWc.get(webContentsId)
}

export function prepareMarkdownAgentSave(contents: WebContents, capture: AgentNativeSaveCapture, signal: AbortSignal): Promise<PreparedAgentNativeSave> {
  const watcher = diskWatcherByWc.get(contents.id)
  return prepareMarkdownNativeSave({
    path: () => savePathByWc.get(contents.id),
    allowed: path => allowedByWc.get(contents.id)?.has(path) === true,
    baseline: () => diskHashByWc.get(contents.id),
    closed: () => contents.isDestroyed(),
    diskCurrent: () => watcher?.isCurrent() ?? Promise.resolve(true),
    beginOwnWrite: () => watcher?.beginOwnWrite(),
    endOwnWrite: path => watcher?.endOwnWrite(path) ?? Promise.resolve(),
    commitDiskHash: (path, sha256) => { diskHashByWc.set(contents.id, { path, sha256 }) },
  }, capture, signal)
}

export function markdownFileRenamed(contents: WebContents, oldPath: string, newPath: string): void {
  const wcId = contents.id
  if (savePathByWc.get(wcId) === oldPath) savePathByWc.set(wcId, newPath)
  if (openPathByWc.get(wcId) === oldPath) openPathByWc.set(wcId, newPath)
  const baseline = diskHashByWc.get(wcId)
  if (baseline?.path === oldPath) diskHashByWc.set(wcId, { path: newPath, sha256: baseline.sha256 })
  const allowed = allowedByWc.get(wcId)
  if (allowed?.has(oldPath)) allowed.add(newPath)
  if (savePathByWc.get(wcId) === newPath) void diskWatcherByWc.get(wcId)?.watch(newPath)
  void renameOwnedAssetDocument(oldPath, newPath).catch((error) => {
    console.warn('[markdown] asset manifest rename sync failed:', error)
  })
  if (!contents.isDestroyed()) contents.send(MARKDOWN_CHANNELS.fileRenamed, newPath)
}

export async function requestMarkdownClose(
  contents: WebContents,
  parent?: BrowserWindow | null,
): Promise<boolean> {
  if (!contents.isDestroyed()) await fenceAgentWorkspaceAuthority(contents)
  if (!dirtyByWc.has(contents.id) || contents.isDestroyed()) return true
  const options = {
    type: 'warning' as const,
    message: tm('closeUnsavedMsg'),
    detail: tm('closeUnsavedDetail'),
    buttons: [tm('btnSave'), tm('btnDontSave'), tm('btnCancel')],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  }
  const { response } =
    parent && !parent.isDestroyed()
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
  if (response === 2) return false
  if (response === 1) {
    const documentPath = savePathByWc.get(contents.id)
    if (documentPath) {
      const discarded = await discardPendingOwnedAssets(documentPath)
      if (discarded.errors.length > 0) {
        console.warn('[markdown] pending asset discard incomplete:', discarded.errors)
      }
    }
    return true
  }
  return closeSaveWaiters.request(contents.id, 'close', () => contents.send(MARKDOWN_CHANNELS.closeSaveRequest))
}

export async function markdownDiscardPendingAssets(contents: WebContents): Promise<void> {
  const documentPath = savePathByWc.get(contents.id)
  if (!documentPath) return
  const discarded = await discardPendingOwnedAssets(documentPath)
  if (discarded.errors.length > 0) {
    console.warn('[markdown] pending asset discard incomplete:', discarded.errors)
  }
}

export function requestMarkdownSave(contents: WebContents, mode: SaveMode): Promise<boolean> {
  if (contents.isDestroyed()) return Promise.resolve(false)
  if (!saveWaiters.has(contents.id) && mode === 'save' && !dirtyByWc.has(contents.id) && savePathByWc.has(contents.id)) {
    return Promise.resolve(true)
  }
  return saveWaiters.request(contents.id, mode, () => contents.send(MARKDOWN_CHANNELS.saveRequest, mode))
}

export function markdownReadText(contents: WebContents): Promise<string> {
  if (contents.isDestroyed()) return Promise.reject(new Error('the document is no longer open'))
  const wcId = contents.id
  const inFlight = readTextInFlight.get(wcId)
  if (inFlight) return inFlight
  const request = new Promise<string>((resolve, reject) => {

    let settled = false
    const settle = (finish: () => void): void => {
      if (settled) return
      settled = true
      clearInterval(retry)
      clearTimeout(timer)
      readTextWaiters.delete(wcId)
      readTextInFlight.delete(wcId)
      finish()
    }
    const retry = setInterval(() => {
      if (contents.isDestroyed()) {
        settle(() => reject(new Error('the document is no longer open')))
        return
      }
      contents.send(MARKDOWN_CHANNELS.readTextRequest)
    }, 250)
    const timer = setTimeout(
      () => settle(() => reject(new Error('timed out reading the document'))),
      30_000,
    )
    readTextWaiters.set(wcId, (result) => {
      settle(() => {
        if ('text' in result) resolve(result.text)
        else reject(new Error(result.error))
      })
    })
    contents.send(MARKDOWN_CHANNELS.readTextRequest)
  })
  readTextInFlight.set(wcId, request)
  return request
}

export function markdownSaveToPath(contents: WebContents, filePath: string): Promise<void> {
  if (contents.isDestroyed()) return Promise.reject(new Error('the document is no longer open'))
  const wcId = contents.id
  let previousPath: string | undefined
  let previousOpenPath: string | undefined
  return saveWaiters.request(wcId, `path:${filePath}`, () => {
    previousPath = savePathByWc.get(wcId)
    previousOpenPath = openPathByWc.get(wcId)
    savePathByWc.set(wcId, filePath)
    const allowed = allowedByWc.get(wcId) ?? new Set<string>()
    allowed.add(filePath)
    allowedByWc.set(wcId, allowed)
    contents.send(MARKDOWN_CHANNELS.saveRequest, 'save')
  }, (ok) => {
    if (ok) return
    if (previousPath === undefined) savePathByWc.delete(wcId)
    else savePathByWc.set(wcId, previousPath)
    if (previousOpenPath === undefined) openPathByWc.delete(wcId)
    else openPathByWc.set(wcId, previousOpenPath)
  }).then(ok => { if (!ok) throw new Error('could not save the document') })
}

async function writeTextAtomic(path: string, text: string, beforeCommit?: () => void | Promise<void>): Promise<void> {
  await atomicWriteFile(path, Buffer.from(text, 'utf8'), beforeCommit)
}


function fileNameStem(raw: string | undefined): string {
  return (raw ?? '')
    .replace(/[/\\:*?"<>|]/g, '_')
    .slice(0, 80)
    .trim()
}

async function resolveSaveTarget(
  e: Electron.IpcMainInvokeEvent,
  mode: SaveMode,
  suggestedName?: string,
  defaultName?: string,
): Promise<string | null | 'canceled'> {
  const current = savePathByWc.get(e.sender.id)
  if (mode === 'save' && current) return current

  if (mode === 'save' && !current && suggestedName) {
    const base = fileNameStem(suggestedName)
    if (base) {
      const dir = configuredDefaultSaveDir(app)
      let target = join(dir, `${base}.md`)
      for (let n = 1; existsSync(target); n++) target = join(dir, `${base}-${n}.md`)
      return target
    }
  }
  const win =
    BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined

  const proposed = fileNameStem(defaultName)
  const defaultPath = proposed
    ?

      join(
        current ? dirname(current) : configuredDefaultSaveDir(app),
        `${proposed}${current ? extname(current) : '.md'}`,
      )
    : current
      ? join(dirname(current), basename(current))
      : join(configuredDefaultSaveDir(app), `${tm('untitledFile')}.md`)
  const picked = await showSaveDialogWithMemory(dialog, win, {
    title: tm('dlgSaveTitle'),
    defaultPath,
    filters: [{ name: tm('filterMarkdown'), extensions: ['md', 'markdown', 'txt', 'json'] }],
  })
  if (picked.canceled || !picked.filePath) return 'canceled'
  return picked.filePath
}

const DISPLAY_IMAGE_EXTS = new Set(Object.keys(EXPORT_IMAGE_MIME_BY_EXT))

async function readRemoteImage(url: string): Promise<ImageData | null> {
  try {
    const resp = await fetchRemoteImage(url)
    if (!resp?.ok) return null
    const bytes = await readBodyCapped(resp, MAX_REMOTE_IMAGE_BYTES)
    const mime = remoteExportImageMime(bytes, resp.headers.get('content-type'), url)
    if (!mime) return null
    return { base64: Buffer.from(bytes).toString('base64'), mime }
  } catch {
    return null
  }
}

function registerImageProtocol(): void {
  protocol.handle('md-asset', async (request) => {
    let target: string
    try {
      target = decodeURIComponent(new URL(request.url).pathname)
    } catch {
      return new Response(null, { status: 400 })
    }
    if (/^\/[a-zA-Z]:\//.test(target)) target = target.slice(1)
    target = resolve(target)
    if (!DISPLAY_IMAGE_EXTS.has(extname(target).toLowerCase()) || !existsSync(target)) {
      return new Response(null, { status: 404 })
    }
    let served: string | null = null
    for (const doc of new Set([...openPathByWc.values(), ...savePathByWc.values()])) {
      const dir = resolve(dirname(doc))

      if (!isInDocDir(target, dir)) continue
      const safe = await resolveSafeRelativeImagePath(doc, relative(dir, target))
      if (safe) {
        served = safe
        break
      }
    }
    if (!served) {

      served = await resolveSafeVaultImagePath(configuredDefaultSaveDir(app), target)
    }
    if (!served) return new Response(null, { status: 403 })
    return net.fetch(pathToFileURL(served).toString())
  })
}

const imageExports = new ImageExportSessions()

let ipcRegistered = false

function registerMarkdownIpc(): void {
  registerAgentWorkspaceIpc()
  if (ipcRegistered) return
  ipcRegistered = true

  registerImageProtocol()

  ipcMain.handle(MARKDOWN_CHANNELS.consumePending, (e) => {
    const pending = openPathByWc.get(e.sender.id) ?? null

    if (pending) warmWikiIndex(configuredDefaultSaveDir(app))
    return pending
  })

  ipcMain.handle(MARKDOWN_CHANNELS.consumeHeadlessExport, (e): string | null => {
    const target = headlessExportTargets.get(e.sender.id) ?? null
    headlessExportTargets.delete(e.sender.id)
    return target
  })

  ipcMain.on(MARKDOWN_CHANNELS.headlessExportDone, (e, result: unknown) => {
    const settle = headlessExportWaiters.get(e.sender.id)
    if (!settle) return
    headlessExportWaiters.delete(e.sender.id)
    const state = result as { ok?: unknown; error?: unknown } | null
    settle({
      ok: state?.ok === true,
      ...(typeof state?.error === 'string' ? { error: state.error } : {}),
    })
  })

  ipcMain.on(MARKDOWN_CHANNELS.ackFileChangedOnDisk, (e, adopted?: { path: string; text: string }) => {
    if (adopted && typeof adopted.text === 'string' && adopted.path === savePathByWc.get(e.sender.id)) {
      diskHashByWc.set(e.sender.id, { path: adopted.path, sha256: createHash('sha256').update(adopted.text).digest('hex') })
    }
    void diskWatcherByWc.get(e.sender.id)?.acknowledge()
  })

  ipcMain.handle(MARKDOWN_CHANNELS.readFile, async (e, path: unknown, observeOnly?: boolean) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('markdown: path not granted to this view')
    }
    const bytes = await readFile(path)
    const source = bytes.toString('utf8')
    if (path === openPathByWc.get(e.sender.id)) await requireAgentWorkspaceFence(e.sender)
    if (!observeOnly && path === savePathByWc.get(e.sender.id)) diskHashByWc.set(e.sender.id, { path, sha256: createHash('sha256').update(bytes).digest('hex') })
    return source
  })

  ipcMain.handle(
    MARKDOWN_CHANNELS.resolveWikiLinks,
    async (_e, request: WikiLinkResolveRequest): Promise<Record<string, WikiLinkResolved>> => {
      const fromPath = typeof request?.fromPath === 'string' ? request.fromPath : ''
      const targets = Array.isArray(request?.targets)
        ? request.targets.filter((t): t is string => typeof t === 'string')
        : []
      const resolved = await resolveWikiLinks(
        targets,
        { fromPath, root: configuredDefaultSaveDir(app) },
        vaultFs,
      )

      return Object.fromEntries(resolved)
    },
  )

  ipcMain.handle(MARKDOWN_CHANNELS.rememberWikiFragment, (_e, path: unknown, fragment: unknown) => {
    if (typeof path !== 'string' || typeof fragment !== 'string') return
    rememberWikiFragment(path, fragment)
  })

  ipcMain.handle(MARKDOWN_CHANNELS.takeWikiFragment, (_e, path: unknown): string =>
    typeof path === 'string' ? takeWikiFragment(path) : '',
  )

  ipcMain.handle(MARKDOWN_CHANNELS.listWikiNotes, async (): Promise<WikiNoteEntry[]> =>
    listWikiNotes(configuredDefaultSaveDir(app), nodeFs()),
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.wikiHeads,
    async (_e, request: WikiHeadsRequest): Promise<WikiHeadEntry[]> => {
      const target = typeof request?.target === 'string' ? request.target : ''
      const fromPath = typeof request?.fromPath === 'string' ? request.fromPath : ''
      return wikiHeads(target, fromPath, configuredDefaultSaveDir(app))
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.createWikiNote,
    async (e, request: WikiCreateNoteRequest): Promise<WikiCreateNoteResult> => {
      const target = typeof request?.target === 'string' ? request.target : ''
      if (!target) return { ok: false }

      const fromPath = savePathByWc.get(e.sender.id) ?? openPathByWc.get(e.sender.id) ?? ''
      const made = await createWikiNote(target, {
        root: configuredDefaultSaveDir(app),
        fromDir: fromPath ? dirname(fromPath) : '',
      }).catch(() => null)
      return made ? { ok: true, ...made } : { ok: false }
    },
  )

  ipcMain.handle(MARKDOWN_CHANNELS.wikiBacklinks, (_e, path: unknown): Promise<WikiBacklink[]> =>
    typeof path === 'string'
      ? wikiBacklinks(configuredDefaultSaveDir(app), path, nodeVaultFs())
      : Promise.resolve([]),
  )

  ipcMain.handle(MARKDOWN_CHANNELS.wikiGraph, (): Promise<WikiGraph> =>
    wikiGraph(configuredDefaultSaveDir(app), nodeVaultFs()),
  )

  ipcMain.handle(MARKDOWN_CHANNELS.wikiTags, (): Promise<{ tag: string; files: string[] }[]> =>
    wikiTags(configuredDefaultSaveDir(app), nodeVaultFs()),
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.save,
    async (e, request: SaveMarkdownRequest): Promise<SaveMarkdownResult> => {
      // 只有 renderer 的 saveRequestAck 才能确认对应的保存，普通保存 IPC 不能消费回执。
      if (typeof request?.text !== 'string') {
        return { ok: false, error: 'markdown: bad save request' }
      }
      if (
        request.imageSources !== undefined &&
        (!Array.isArray(request.imageSources) ||
          request.imageSources.some((source) => typeof source !== 'string'))
      ) {
        return { ok: false, error: 'markdown: bad image references' }
      }
      const mode: SaveMode = request.mode === 'saveAs' ? 'saveAs' : 'save'
      const pathAtRequest = savePathByWc.get(e.sender.id)
      let releaseReservation: (() => void) | undefined
      try {
        if (pathAtRequest) releaseReservation = reserveNativeDocumentSave(pathAtRequest, `gui-markdown:${e.sender.id}:${randomUUID()}`)
        const pendingAtRequest = pathAtRequest ? await pendingOwnedAssetsForDocument(pathAtRequest) : []
        const suggestedName =
          typeof request.suggestedName === 'string' ? request.suggestedName : undefined
        const defaultName =
          typeof request.defaultName === 'string' ? request.defaultName : undefined
        const target = await resolveSaveTarget(e, mode, suggestedName, defaultName)
        if (target === 'canceled') return { ok: true, canceled: true }
        if (!target) return { ok: false, error: 'markdown: no save target' }
        if (!pathAtRequest || resolve(pathAtRequest) !== resolve(target)) {
          releaseReservation?.()
          releaseReservation = reserveNativeDocumentSave(target, `gui-markdown-target:${e.sender.id}:${randomUUID()}`)
        }
        const currentPath = pathAtRequest
        const isNewPath = !currentPath || relative(currentPath, target) !== ''
        if (!isNewPath && mode === 'saveAs' && request.preserveOriginal) {
          return { ok: false, error: 'markdown: select a different path to preserve both versions', conflict: true }
        }
        const imageSources = [...(request.imageSources ?? [])]
        const knownImageSources = new Set(imageSources)
        for (const source of extractMarkdownImageSources(request.text)) {
          if (knownImageSources.has(source)) continue
          knownImageSources.add(source)
          imageSources.push(source)
        }
        const prepared =
          currentPath && resolve(dirname(currentPath)) !== resolve(dirname(target))
            ? await prepareAssetsForSaveAs(currentPath, target, request.text, imageSources)
            : null
        const textToWrite = prepared?.text ?? request.text
        const savedImageSources = prepared?.imageSources ?? imageSources
        const watcher = diskWatcherByWc.get(e.sender.id)
        if (watcher && !isNewPath && request.overwrite !== true && !(await watcher.isCurrent())) {
          if (prepared) await rollbackPreparedSaveAsAssets(prepared).catch(() => {})
          return { ok: false, error: 'markdown: file changed on disk', conflict: true }
        }
        let commitIdentity: (() => void) | undefined
        let guardCommit: (() => void | Promise<void>) | undefined
        if (!isNewPath) {
          const frameAtPrepare = e.sender.mainFrame
          const frameProcessAtPrepare = frameAtPrepare?.processId
          const frameRouteAtPrepare = frameAtPrepare?.routingId
          const openPathAtPrepare = openPathByWc.get(e.sender.id)
          const allowedAtPrepare = allowedByWc.get(e.sender.id)
          const baselineAtPrepare = diskHashByWc.get(e.sender.id)
          const assertSameNativeTarget = () => {
            if (
              e.sender.isDestroyed() ||
              e.sender.mainFrame !== frameAtPrepare ||
              e.sender.mainFrame?.processId !== frameProcessAtPrepare ||
              e.sender.mainFrame?.routingId !== frameRouteAtPrepare ||
              savePathByWc.get(e.sender.id) !== target ||
              openPathByWc.get(e.sender.id) !== openPathAtPrepare ||
              allowedByWc.get(e.sender.id) !== allowedAtPrepare ||
              !allowedAtPrepare?.has(target) ||
              diskWatcherByWc.get(e.sender.id) !== watcher ||
              diskHashByWc.get(e.sender.id) !== baselineAtPrepare
            )
              throw new MarkdownSaveConflict(
                'SAVE_CONFLICT: Markdown save target changed during identity preparation',
              )
          }
          assertSameNativeTarget()
          commitIdentity = await prepareNativeSaveIdentity(e.sender, target)
          assertSameNativeTarget()
          const assertWatcherCurrent = async () => {
            if (watcher && request.overwrite !== true && !(await watcher.isCurrent())) {
              throw new MarkdownSaveConflict('markdown: file changed on disk')
            }
          }
          await assertWatcherCurrent()
          assertSameNativeTarget()
          // Recheck after disk staging and before *each* rename retry; a read
          // before staging cannot authorize overwriting a later external edit.
          guardCommit = async () => {
            await assertWatcherCurrent()
            if (request.overwrite !== true && baselineAtPrepare && relative(target, baselineAtPrepare.path) === '') {
              await assertSavedMarkdownHash(target, baselineAtPrepare.sha256)
            }
            assertSameNativeTarget()
          }
        }
        watcher?.beginOwnWrite()
        try {
          await writeTextAtomic(target, textToWrite, guardCommit)
          commitIdentity?.()
          diskHashByWc.set(e.sender.id, { path: target, sha256: createHash('sha256').update(Buffer.from(textToWrite, 'utf8')).digest('hex') })
        } catch (error) {
          if (prepared) await rollbackPreparedSaveAsAssets(prepared).catch(() => {})
          throw error
        } finally {
          await watcher?.endOwnWrite(!isNewPath ? (savePathByWc.get(e.sender.id) ?? target) : target)
        }
        savePathByWc.set(e.sender.id, target)

        openPathByWc.set(e.sender.id, target)
        const allowed = allowedByWc.get(e.sender.id) ?? new Set<string>()
        allowed.add(target)
        allowedByWc.set(e.sender.id, allowed)
        // The renderer acknowledges clean only if no edits arrived while the save was in flight.
        const pendingNames = prepared
          ? prepared.created.map((record) => record.name)
          : currentPath && resolve(currentPath) === resolve(target)
            ? pendingAtRequest
            : []
        const reconciled = await reconcileOwnedAssets(target, savedImageSources, { pendingNames })
        if (reconciled.errors.length > 0) {
          console.warn('[markdown] asset reconciliation incomplete:', reconciled.errors)
        }
        if (mode === 'saveAs' && currentPath && resolve(currentPath) !== resolve(target)) {
          const sourceResolved = await resolveSourcePendingAfterSaveAs(
            currentPath,
            pendingAtRequest,
          )
          if (sourceResolved.errors.length > 0) {
            console.warn(
              '[markdown] source asset reconciliation incomplete:',
              sourceResolved.errors,
            )
          }
        }
        if (isNewPath) fileSavedHook?.(e.sender, target)
        return {
          ok: true,
          path: target,
          ...(prepared?.rewrites.length
            ? { imageRewrites: prepared.rewrites, writtenText: textToWrite }
            : {}),
        }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err),
          ...(err instanceof MarkdownSaveConflict ? { conflict: true } : {}) }
      } finally {
        releaseReservation?.()
      }
    },
  )

  ipcMain.handle(MARKDOWN_CHANNELS.pickImage, async (e): Promise<string | null> => {
    const docPath = savePathByWc.get(e.sender.id)
    if (!docPath) return null
    const win =
      BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
    const picked = await showOpenDialogWithMemory(dialog, win, {
      title: tm('dlgPickImage'),
      filters: [{ name: tm('filterImages'), extensions: EXPORT_IMAGE_EXTS }],
      properties: ['openFile'],
    })
    const source = picked.filePaths[0]
    if (picked.canceled || !source) return null
    return copyImageIntoOwnedAssets(docPath, source)
  })

  ipcMain.handle(
    MARKDOWN_CHANNELS.saveImage,
    async (e, data: { base64?: unknown; ext?: unknown }): Promise<string | null> => {
      const docPath = savePathByWc.get(e.sender.id)
      const ext = String(data?.ext ?? '').toLowerCase()
      if (!docPath || typeof data?.base64 !== 'string' || !data.base64) return null
      if (!EXPORT_IMAGE_EXTS.includes(ext)) return null
      if (data.base64.length > Math.ceil(MAX_PASTED_IMAGE_BYTES / 3) * 4) return null
      return writeImageIntoOwnedAssets(docPath, `image.${ext}`, Buffer.from(data.base64, 'base64'))
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.aiGenerateImage,
    (e, op: { prompt?: unknown; aspectRatio?: unknown }) =>
      generateImageTool(
        () => loadElectronAiSettings(join(app.getPath('userData'), 'ai-settings.json')),
        {
          prompt: String(op?.prompt ?? ''),
          aspectRatio: op?.aspectRatio ? String(op.aspectRatio) : undefined,
        },

        { mediaRoots: documentMediaRoots(markdownFilePath(e.sender.id), undefined) },
      ),
  )

  const imageHostConfigPath = (): string => join(app.getPath('userData'), 'markdown-settings.json')

  const readImageHostConfig = async (): Promise<ImageHostConfig | null> => {
    try {
      const raw = JSON.parse(await readFile(imageHostConfigPath(), 'utf8'))
      return normalizeImageHostConfig(raw?.imageHost ?? null)
    } catch {
      return null
    }
  }

  ipcMain.handle(MARKDOWN_CHANNELS.getImageHost, async (): Promise<ImageHostConfig | null> => {
    return readImageHostConfig()
  })

  ipcMain.handle(
    MARKDOWN_CHANNELS.setImageHost,
    async (_e, config: unknown): Promise<ImageHostConfig | null> => {

      const normalized = normalizeImageHostConfig(config)

      if (normalized === null && config !== null) return null
      let file: Record<string, unknown>
      try {
        file = JSON.parse(await readFile(imageHostConfigPath(), 'utf8'))
      } catch {
        file = {}
      }
      file.imageHost = normalized
      await atomicWriteFile(imageHostConfigPath(), Buffer.from(JSON.stringify(file, null, 2)))
      return normalized
    },
  )

  ipcMain.handle(MARKDOWN_CHANNELS.getMarkdownTheme, async (): Promise<MarkdownTheme> => {
    try {
      const raw = JSON.parse(await readFile(imageHostConfigPath(), 'utf8'))
      return normalizeMarkdownTheme(raw?.markdownTheme)
    } catch {
      return 'default'
    }
  })

  ipcMain.handle(
    MARKDOWN_CHANNELS.setMarkdownTheme,
    async (_e, theme: unknown): Promise<MarkdownTheme> => {
      const normalized = normalizeMarkdownTheme(theme)
      let file: Record<string, unknown>
      try {
        file = JSON.parse(await readFile(imageHostConfigPath(), 'utf8'))
      } catch {
        file = {}
      }
      file.markdownTheme = normalized
      await atomicWriteFile(imageHostConfigPath(), Buffer.from(JSON.stringify(file, null, 2)))
      return normalized
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.uploadImage,
    async (
      _e,
      data: { base64?: unknown; ext?: unknown; name?: unknown },
    ): Promise<{ ok: boolean; url?: string; error?: string }> => {
      const ext = String(data?.ext ?? '').toLowerCase()
      if (!EXPORT_IMAGE_EXTS.includes(ext)) return { ok: false, error: 'unsupported image type' }
      if (typeof data?.base64 !== 'string' || !data.base64)
        return { ok: false, error: 'missing image data' }
      if (data.base64.length > Math.ceil(MAX_PASTED_IMAGE_BYTES / 3) * 4)
        return { ok: false, error: 'image too large' }
      const config = await readImageHostConfig()
      if (!isImageHostUsable(config)) return { ok: false, error: 'no usable image host configured' }
      return uploadImageToHost(config, {
        bytes: Buffer.from(data.base64, 'base64'),
        ext,
      })
    },
  )

  ipcMain.handle(MARKDOWN_CHANNELS.checkResourcePaths, (e, paths: unknown) => {
    if (!Array.isArray(paths) || paths.length > 128 || paths.some(path => typeof path !== 'string' || path.length > 4096))
      throw new Error('Invalid Markdown resource list')
    return checkMarkdownResourcePaths(savePathByWc.get(e.sender.id), paths)
  })

  ipcMain.handle(MARKDOWN_CHANNELS.saveImageAs, async (e, src: unknown) => {
    if (typeof src !== 'string') return { ok: false }
    const win = BrowserWindow.fromWebContents(e.sender)
    return saveImageFromUrl(win, src, {
      title: tm('dlgSaveImage'),
      fallbackDir: configuredDefaultSaveDir(app),
    })
  })

  ipcMain.handle(
    MARKDOWN_CHANNELS.readImage,
    async (e, src: unknown): Promise<ImageData | null> => {
      if (typeof src !== 'string') return null
      if (/^https?:/i.test(src)) return readRemoteImage(src)
      const docPath = savePathByWc.get(e.sender.id)
      if (!docPath || /^[a-z][a-z0-9+.-]*:/i.test(src)) return null
      const target = await resolveSafeRelativeImagePath(docPath, src)
      if (!target) return null
      const mime = EXPORT_IMAGE_MIME_BY_EXT[extname(target).toLowerCase()]
      if (!mime || !existsSync(target)) return null
      try {
        return { base64: (await readFile(target)).toString('base64'), mime }
      } catch {
        return null
      }
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.exportDocx,
    async (e, request: ExportDocxRequest): Promise<ExportResult> => {
      if (typeof request?.base64 !== 'string' || !request.base64) {
        return { ok: false, error: 'markdown: bad export request' }
      }
      const safeName =
        String(request.suggestedName || tm('untitledFile'))
          .replace(/[/\\:*?"<>|]/g, '_')
          .slice(0, 80)
          .trim() || tm('untitledFile')
      try {
        const bytes = Buffer.from(request.base64, 'base64')
        if (request.mode === 'openInDocs') {

          const target = await writeMarkdownConversion(
            await markdownConversionSession(),
            safeName,
            bytes,
          )
          docxExportedHook?.(target)
          return { ok: true, path: target }
        }
        const win =
          BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
        const picked = await showSaveDialogWithMemory(
          dialog,
          win,
          {
            defaultPath: `${safeName}.docx`,
            filters: [{ name: 'Word', extensions: ['docx'] }],
          },
          configuredDefaultSaveDir(app),
        )
        if (picked.canceled || !picked.filePath) return { ok: true, canceled: true }
        const target = picked.filePath
        await writeGeneratedOutput(target, () => bytes, assertExportTargetClosed)
        return { ok: true, path: picked.filePath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  // 无弹窗沙盒渲染 Markdown 打印 HTML 为 Base64 PDF 数据（供 Agent 视觉审阅复用）
  ipcMain.handle(
    MARKDOWN_CHANNELS.renderPdfBuffer,
    async (e, html: string): Promise<{ ok: boolean; base64?: string; error?: string }> => {
      if (e.sender.isDestroyed()) return { ok: false, error: 'Window closed' }
      if (typeof html !== 'string' || !html.trim()) return { ok: false, error: 'Empty document' }
      try {
        const pdf = await printMarkdownPdf(html)
        if (e.sender.isDestroyed()) return { ok: false, error: 'Document closed during render' }
        return { ok: true, base64: pdf.toString('base64') }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.exportPdf,
    async (e, request: ExportPdfRequest): Promise<ExportResult> => {
      if (typeof request?.html !== 'string' || !request.html) {
        return { ok: false, error: 'markdown: bad export request' }
      }
      const safeName =
        String(request.suggestedName || tm('untitledFile'))
          .replace(/[/\\:*?"<>|]/g, '_')
          .slice(0, 80)
          .trim() || tm('untitledFile')
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined

      const picked =
        isHeadlessMode() && typeof request.outPath === 'string' && request.outPath
          ? { canceled: false, filePath: request.outPath }
          : await showSaveDialogWithMemory(
              dialog,
              win,
              {
                defaultPath: `${safeName}.pdf`,
                filters: [{ name: 'PDF', extensions: ['pdf'] }],
              },
              configuredDefaultSaveDir(app),
            )
      if (picked.canceled || !picked.filePath) return { ok: true, canceled: true }
      try {
        const target = picked.filePath
        await writeGeneratedOutput(target, () => printMarkdownPdf(request.html), assertExportTargetClosed)
        openExportedPdf(picked.filePath)
        return { ok: true, path: picked.filePath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )


  ipcMain.handle(
    MARKDOWN_CHANNELS.prepareImageExport,
    async (e, request: ExportPdfRequest): Promise<ImageExportPreparation> => {
      if (typeof request?.html !== 'string' || !request.html)
        return { ok: false, error: 'Empty document' }
      let id: string | undefined
      try {
        const win = BrowserWindow.fromWebContents(e.sender) ?? undefined
        const picked = await showOpenDialogWithMemory(
          dialog,
          win,
          {
            properties: ['openDirectory', 'createDirectory'],
          },
          configuredDefaultSaveDir(app),
        )
        if (picked.canceled || !picked.filePaths[0]) return { ok: true, canceled: true }
        id = await imageExports.start(
          e.sender.id,
          picked.filePaths[0],
          String(request.suggestedName || tm('untitledFile')),
        )
        const pdf = await printMarkdownPdf(request.html)
        if (e.sender.isDestroyed()) throw new Error('Document closed during export')
        return { ok: true, id, pdfBase64: pdf.toString('base64') }
      } catch (err) {
        if (id) await imageExports.finish(e.sender.id, id, false).catch(() => {})
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )
  ipcMain.handle(
    MARKDOWN_CHANNELS.writeExportImage,
    async (e, id: string, page: number, base64: string) => {
      try {
        await imageExports.write(e.sender.id, id, page, base64)
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    MARKDOWN_CHANNELS.finishImageExport,
    async (e, id: string, success: boolean): Promise<ExportResult> => {
      try {
        const dir = await imageExports.finish(e.sender.id, id, success === true)
        if (!dir) return { ok: true, canceled: true }
        shell.showItemInFolder(join(dir, 'page-01.png'))
        return { ok: true, path: dir }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )


  ipcMain.on(MARKDOWN_CHANNELS.dirtyChanged, (e, dirty: unknown) => {
    if (dirty === true) dirtyByWc.add(e.sender.id)
    else dirtyByWc.delete(e.sender.id)
  })

  ipcMain.on(MARKDOWN_CHANNELS.closeSaveResult, (e, ok: unknown) => {
    closeSaveWaiters.ack(e.sender.id, ok === true)
  })

  ipcMain.on(MARKDOWN_CHANNELS.readTextResult, (e, result: unknown) => {
    const waiter = readTextWaiters.get(e.sender.id)
    readTextWaiters.delete(e.sender.id)
    if (!waiter) return
    if (result && typeof result === 'object' && 'text' in result) {
      waiter({ text: String((result as { text: unknown }).text) })
    } else {
      waiter({ error: 'the document could not be read' })
    }
  })

  ipcMain.on(MARKDOWN_CHANNELS.saveRequestAck, (e, ok: unknown) => {
    saveWaiters.ack(e.sender.id, ok === true)
  })

  ipcMain.removeHandler(MARKDOWN_CHANNELS.getLanguage)
  ipcMain.handle(MARKDOWN_CHANNELS.getLanguage, () => getUiLang())
}

function grantAndTrack(wc: WebContents, openPath?: string | null): void {
  const wcId = wc.id
  const watcher = createDocumentDiskWatcher((path) => {
    if (!wc.isDestroyed()) wc.send(MARKDOWN_CHANNELS.fileChangedOnDisk, path)
  })
  diskWatcherByWc.set(wcId, watcher)
  if (openPath && existsSync(openPath)) {
    openPathByWc.set(wcId, openPath)
    savePathByWc.set(wcId, openPath)
    allowedByWc.set(wcId, new Set([openPath]))
    void watcher.watch(openPath)
  }
  wc.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url, { allowedProtocols: ['http:', 'https:', 'mailto:'] })
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })
  wc.once('destroyed', () => {
    void imageExports
      .dispose(wcId)
      .catch((err) => console.warn('[markdown] image export cleanup:', err))
    diskWatcherByWc.get(wcId)?.dispose()
    diskWatcherByWc.delete(wcId)
    openPathByWc.delete(wcId)
    allowedByWc.delete(wcId)
    savePathByWc.delete(wcId)
    diskHashByWc.delete(wcId)
    dirtyByWc.delete(wcId)
    closeSaveWaiters.cancel(wcId)
    saveWaiters.cancel(wcId)
  })
}

const headlessExportTargets = new Map<number, string>()

const headlessExportWaiters = new Map<number, (result: HeadlessMarkdownReport) => void>()

interface HeadlessMarkdownReport {
  ok: boolean
  error?: string
}

export async function exportMarkdownPdfHeadless(
  input: string,
  outPath: string,
  timeoutMs = 180_000,
): Promise<void> {
  registerMarkdownIpc()
  const win = new BrowserWindow({
    show: false,
    width: 1200,
    height: 850,
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  const wcId = win.webContents.id
  grantAndTrack(win.webContents, input)
  headlessExportTargets.set(wcId, outPath)
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    const report = await new Promise<HeadlessMarkdownReport>((resolve) => {
      headlessExportWaiters.set(wcId, resolve)
      win.webContents.on('render-process-gone', (_event, details) =>
        resolve({ ok: false, error: `markdown renderer stopped (${details.reason})` }),
      )
      timer = setTimeout(
        () => resolve({ ok: false, error: `markdown export timed out after ${timeoutMs}ms` }),
        timeoutMs,
      )
      void win.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'markdown'))
    })
    if (!report.ok) throw new Error(report.error ?? 'markdown export failed')
  } finally {
    if (timer) clearTimeout(timer)
    headlessExportWaiters.delete(wcId)
    headlessExportTargets.delete(wcId)
    if (!win.isDestroyed()) win.destroy()
  }
}

export function createMarkdownView(openPath?: string | null): WebContentsView {
  registerMarkdownIpc()
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  grantAndTrack(view.webContents, openPath)
  grantInlineCompletion(view.webContents, 'markdown', rendererUrl(runtime.rendererUrl, 'markdown'))
  void view.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'markdown'))
  return view
}

export function startMarkdownStandalone(): void {
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))
  configureMarkdownRuntime({
    preloadPath: join(__dirname, '../preload/index.js'),
    rendererUrl: process.env.ELECTRON_RENDERER_URL,
    rendererFile: join(__dirname, '../renderer/index.html'),
  })
  void app.whenReady().then(() => {
    installRendererProtocol({ markdown: join(__dirname, '../renderer') })
    registerMarkdownIpc()
    const win = new BrowserWindow({
      width: 1200,
      height: 850,
      webPreferences: {
        preload: runtime.preloadPath,
        contextIsolation: true,
        nodeIntegration: false,
        sandbox: true,
      },
    })
    const argPath = process.argv.slice(1).find((a) => /\.(md|markdown)$/i.test(a) && existsSync(a))
    grantAndTrack(win.webContents, argPath)
    grantInlineCompletion(win.webContents, 'markdown', rendererUrl(runtime.rendererUrl, 'markdown'))
    void win.loadURL(rendererUrl(runtime.rendererUrl, 'markdown'))
  })
  app.on('window-all-closed', () => app.quit())
}
