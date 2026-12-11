import { grantInlineCompletion } from '../../../../packages/electron-utils/src/inline-completion-main'
import { loadElectronAiSettings } from '../../../../packages/electron-utils/src/ai-settings-main'
import { RendererSaveQueue } from '../../../../packages/electron-utils/src/renderer-save-queue'
import {
  registerAgentWorkspaceIpc,
  fenceAgentWorkspaceAuthority,
  requireAgentWorkspaceFence,
  callAgentWorkspace,
} from '../../../../packages/electron-utils/src/agent-workspace-main'
import {
  prepareNativeSaveIdentity,
  reserveNativeDocumentSave,
  type PreparedAgentNativeSave,
} from '../../../../packages/electron-utils/src/agent-native-save-main'
import type { AgentNativeSaveCapture } from '../../../../packages/electron-utils/src/agent-workspace-save-wire'
import { randomUUID } from 'node:crypto'
import { preparePdfNativeSave } from './agent-native-save'
import { PdfNativeSourceVersions, pdfSourceSha256 } from './pdf-native-source'
import {
  constants,
  copyFileSync,
  existsSync,
  linkSync,
  readFileSync,
  realpathSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { open, readFile, stat, writeFile } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import { BrowserWindow, WebContentsView, app, dialog, ipcMain, shell } from 'electron'
import type { WebContents } from 'electron'
import {
  buildPrintableHtml,
  configuredAuthorName,
  configuredDefaultSaveDir,
  contextMenuLabels,
  installContextMenu,
  installNavigationGuard,
  printHtmlToPdf,
  safeExternalUrl,
  showOpenDialogWithMemory,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
} from '@neuprose/electron-utils'
import { createI18n, getUiLang } from '@neuprose/i18n'
import { generateImageTool, documentMediaRoots } from '@neuprose/ai-search'
import { PDF_CHANNELS, PDF_READ_CHUNK_BYTES } from '../shared/ipc'
import { printJobOptions, printOutcome } from '@neuprose/electron-utils/print-job'
import {
  printFileViaCups,
  printPdfViaCups,
  printToPdfOptionsFor,
} from '@neuprose/electron-utils/print-cups'
import { DRIVER_OPTION_NAMES, queryPrinterOptions } from '@neuprose/electron-utils/printer-options'

function validPrintPages(pages: unknown): number[] | undefined {
  if (pages === undefined) return undefined
  if (!Array.isArray(pages) || pages.length === 0 || pages.length > 100_000) return undefined
  const clean = pages.filter((n) => typeof n === 'number' && Number.isInteger(n) && n >= 1)
  return clean.length === pages.length ? clean : undefined
}
import { CertificateEncryptionError, WrongPasswordError, decryptDocument } from './pdf-crypt'
import { buildExportImagePaths, hasValidExportPageNumbers } from './export-images'
import type {
  ExportImagesRequest,
  ExportImagesResult,
  PdfAutoRenameResult,
  ExtractPagesRequest,
  ExtractPagesResult,
  InsertBlankPageRequest,
  InsertBlankPageResult,
  InsertPdfRequest,
  InsertPdfResult,
  MergePagesRequest,
  MergePagesResult,
  MergePdfRequest,
  MergePdfResult,
  PagePreviewRequest,
  ReplacePagesRequest,
  ReplacePagesResult,
  RestoreFileRequest,
  RestoreFileResult,
  SetPageSizeRequest,
  SetPageSizeResult,
  SplitPagesRequest,
  SplitPagesResult,
  SplitPdfRequest,
  SplitPdfResult,
  SavePdfRequest,
  SavePdfResult,
  CropPagesRequest,
  CropPagesResult,
  CreateDocumentRequest,
  CreateDocumentResult,
  TextEditValidation,
  ValidateTextEditsRequest,
} from '../shared/ipc'
import type { SavedSignature } from '../shared/ipc'
import { writePdfAtomically } from './atomic-write'
import { exportReviewedWorksheet } from './reviewed-table-workbook'
import {
  cropPagesBytes,
  extractPagesBytes,
  insertBlankPageBytes,
  insertPdfBytes,
  mergePagesBytes,
  mergePdfBytes,
  readStaticFormFills,
  replacePagesBytes,
  savePdfToPath,
  serializePdfSave,
  setPageSizeBytes,
  splitPagesBytes,
  splitPdfBytes,
} from './save-pdf'
import { readPdfOcrReviews, writePdfOcrReview, writePdfRegionReview } from './ocr-review-store'
import { readPdfText } from './read-text'
import { shrinkDocument } from './pdf-shrink'
import { PDFDocument } from 'pdf-lib'
import {
  addSignature,
  isSignatureData,
  loadSignatures,
  removeSignature,
  saveSignatures,
} from './signature-store'
import { uniqueGeneratedPdfPath } from './generated-output'
import { validateRedactionRegions } from './redaction'

const tDlg = createI18n({
  zh: {
    dlgExportImages: '导出图片到文件夹',
    dlgExtract: '抽取页面为 PDF',
    dlgInsert: '选择要导入的 PDF',
    dlgSplit: '拆分 PDF 到文件夹',
    dlgMerge: '选择要合并的 PDF',
    dlgMergeSave: '合并 PDF 保存为',
    dlgMergePages: '合并页面保存为',
    dlgReplace: '选择用于替换的 PDF',
    dlgSplitPages: '拆分页面保存为',
    dlgRedactCopy: '保存涂黑副本为',
    filterPdf: 'PDF 文档',
    closeUnsavedMsg: '此 PDF 有未保存的更改。',
    closeUnsavedDetail: '关闭前是否保存？',
    btnSave: '保存',
    btnDontSave: '不保存',
    btnCancel: '取消',
  },
  en: {
    dlgExportImages: 'Export Images to Folder',
    dlgExtract: 'Extract Pages as PDF',
    dlgInsert: 'Choose a PDF to Import',
    dlgSplit: 'Split PDF into Folder',
    dlgMerge: 'Choose PDFs to Merge',
    dlgMergeSave: 'Save Merged PDF As',
    dlgMergePages: 'Save Merged Pages As',
    dlgReplace: 'Choose a Replacement PDF',
    dlgSplitPages: 'Save Split Pages As',
    dlgRedactCopy: 'Save Redacted Copy As',
    filterPdf: 'PDF Documents',
    closeUnsavedMsg: 'This PDF has unsaved changes.',
    closeUnsavedDetail: 'Do you want to save them before closing?',
    btnSave: 'Save',
    btnDontSave: "Don't Save",
    btnCancel: 'Cancel',
  },
  vi: {
    dlgExportImages: 'Xuất hình ảnh vào thư mục',
    dlgExtract: 'Trích xuất các trang dưới dạng PDF',
    dlgInsert: 'Chọn một tệp PDF để nhập',
    dlgSplit: 'Tách PDF vào thư mục',
    dlgMerge: 'Chọn các tệp PDF để ghép',
    dlgMergeSave: 'Lưu tệp PDF đã ghép dưới dạng',
    dlgMergePages: 'Lưu các trang đã ghép dưới dạng',
    dlgReplace: 'Chọn một tệp PDF thay thế',
    dlgSplitPages: 'Lưu các trang đã tách dưới dạng',
    dlgRedactCopy: 'Lưu bản sao đã che thông tin dưới dạng',
    filterPdf: 'Tài liệu PDF',
    closeUnsavedMsg: 'Tệp PDF này có những thay đổi chưa được lưu.',
    closeUnsavedDetail: 'Bạn có muốn lưu các thay đổi trước khi đóng không?',
    btnSave: 'Lưu',
    btnDontSave: 'Không lưu',
    btnCancel: 'Hủy',
  },
  tr: {
    dlgExportImages: 'Görselleri klasöre aktar',
    dlgExtract: 'Sayfaları PDF olarak ayıkla',
    dlgInsert: 'İçe aktarılacak bir PDF seçin',
    dlgSplit: "PDF'yi klasöre böl",
    dlgMerge: 'Birleştirilecek PDF dosyalarını seçin',
    dlgMergeSave: "Birleştirilmiş PDF'yi farklı kaydet",
    dlgMergePages: 'Birleştirilmiş sayfaları farklı kaydet',
    dlgReplace: 'Yerine konacak bir PDF seçin',
    dlgSplitPages: 'Bölünmüş sayfaları farklı kaydet',
    dlgRedactCopy: 'Karartılmış kopyayı farklı kaydet',
    filterPdf: 'PDF belgeleri',
    closeUnsavedMsg: 'Bu PDF kaydedilmemiş değişiklikler içeriyor.',
    closeUnsavedDetail: 'Kapatmadan önce değişiklikleri kaydetmek istiyor musunuz?',
    btnSave: 'Kaydet',
    btnDontSave: 'Kaydetme',
    btnCancel: 'İptal',
  },
  ja: {
    dlgExportImages: '画像をフォルダに書き出す',
    dlgExtract: 'ページを PDF として抽出',
    dlgInsert: 'インポートする PDF を選択',
    dlgSplit: 'PDF をフォルダに分割',
    dlgMerge: '結合する PDF を選択',
    dlgMergeSave: '結合した PDF の保存先',
    dlgMergePages: '結合したページの保存先',
    dlgReplace: '差し替え用の PDF を選択',
    dlgSplitPages: '分割したページの保存先',
    dlgRedactCopy: '墨消し済みコピーの保存先',
    filterPdf: 'PDF ドキュメント',
    closeUnsavedMsg: 'この PDF に未保存の変更があります。',
    closeUnsavedDetail: '閉じる前に保存しますか？',
    btnSave: '保存',
    btnDontSave: '保存しない',
    btnCancel: 'キャンセル',
  },
  ko: {
    dlgExportImages: '이미지를 폴더로 내보내기',
    dlgExtract: '페이지를 PDF로 추출',
    dlgInsert: '가져올 PDF 선택',
    dlgSplit: 'PDF를 폴더로 분할',
    dlgMerge: '병합할 PDF 선택',
    dlgMergeSave: '병합된 PDF 저장',
    dlgMergePages: '합쳐진 페이지 저장',
    dlgReplace: '교체할 PDF 선택',
    dlgSplitPages: '분할된 페이지 저장',
    dlgRedactCopy: '마스킹된 복사본 저장',
    filterPdf: 'PDF 문서',
    closeUnsavedMsg: '이 PDF에 저장하지 않은 변경 사항이 있습니다.',
    closeUnsavedDetail: '닫기 전에 저장하시겠습니까?',
    btnSave: '저장',
    btnDontSave: '저장 안 함',
    btnCancel: '취소',
  },
  fr: {
    dlgExportImages: 'Exporter les images vers un dossier',
    dlgExtract: 'Extraire les pages en PDF',
    dlgInsert: 'Choisir un PDF à importer',
    dlgSplit: 'Diviser le PDF dans un dossier',
    dlgMerge: 'Choisir les PDF à fusionner',
    dlgMergeSave: 'Enregistrer le PDF fusionné sous',
    dlgMergePages: 'Enregistrer les pages fusionnées sous',
    dlgReplace: 'Choisir un PDF de remplacement',
    dlgSplitPages: 'Enregistrer les pages divisées sous',
    dlgRedactCopy: 'Enregistrer la copie caviardée sous',
    filterPdf: 'Documents PDF',
    closeUnsavedMsg: 'Ce PDF contient des modifications non enregistrées.',
    closeUnsavedDetail: 'Voulez-vous les enregistrer avant de fermer ?',
    btnSave: 'Enregistrer',
    btnDontSave: 'Ne pas enregistrer',
    btnCancel: 'Annuler',
  },
  de: {
    dlgExportImages: 'Bilder in Ordner exportieren',
    dlgExtract: 'Seiten als PDF extrahieren',
    dlgInsert: 'Zu importierendes PDF wählen',
    dlgSplit: 'PDF in Ordner aufteilen',
    dlgMerge: 'Zu vereinende PDFs wählen',
    dlgMergeSave: 'Zusammengeführtes PDF speichern unter',
    dlgMergePages: 'Zusammengefasste Seiten speichern unter',
    dlgReplace: 'Ersatz-PDF wählen',
    dlgSplitPages: 'Geteilte Seiten speichern unter',
    dlgRedactCopy: 'Geschwärzte Kopie speichern unter',
    filterPdf: 'PDF-Dokumente',
    closeUnsavedMsg: 'Dieses PDF enthält ungespeicherte Änderungen.',
    closeUnsavedDetail: 'Vor dem Schließen speichern?',
    btnSave: 'Speichern',
    btnDontSave: 'Nicht speichern',
    btnCancel: 'Abbrechen',
  },
  es: {
    dlgExportImages: 'Exportar imágenes a una carpeta',
    dlgExtract: 'Extraer páginas como PDF',
    dlgInsert: 'Elegir un PDF para importar',
    dlgSplit: 'Dividir PDF en una carpeta',
    dlgMerge: 'Elegir PDF para combinar',
    dlgMergeSave: 'Guardar PDF combinado como',
    dlgMergePages: 'Guardar páginas combinadas como',
    dlgReplace: 'Elegir un PDF de reemplazo',
    dlgSplitPages: 'Guardar páginas divididas como',
    dlgRedactCopy: 'Guardar copia censurada como',
    filterPdf: 'Documentos PDF',
    closeUnsavedMsg: 'Este PDF tiene cambios sin guardar.',
    closeUnsavedDetail: '¿Quieres guardarlos antes de cerrar?',
    btnSave: 'Guardar',
    btnDontSave: 'No guardar',
    btnCancel: 'Cancelar',
  },
  th: {
    dlgExportImages: 'ส่งออกรูปภาพไปยังโฟลเดอร์',
    dlgExtract: 'แยกหน้าเป็น PDF',
    dlgInsert: 'เลือก PDF ที่จะนำเข้า',
    dlgSplit: 'แยก PDF ไปยังโฟลเดอร์',
    dlgMerge: 'เลือก PDF ที่จะรวม',
    dlgMergeSave: 'บันทึก PDF ที่รวมแล้วเป็น',
    dlgMergePages: 'บันทึกหน้าที่รวมแล้วเป็น',
    dlgReplace: 'เลือก PDF สำหรับแทนที่',
    dlgSplitPages: 'บันทึกหน้าที่แยกแล้วเป็น',
    dlgRedactCopy: 'บันทึกสำเนาที่ปิดทับเป็น',
    filterPdf: 'เอกสาร PDF',
    closeUnsavedMsg: 'PDF นี้มีการเปลี่ยนแปลงที่ยังไม่ได้บันทึก',
    closeUnsavedDetail: 'ต้องการบันทึกก่อนปิดหรือไม่?',
    btnSave: 'บันทึก',
    btnDontSave: 'ไม่บันทึก',
    btnCancel: 'ยกเลิก',
  },
  id: {
    dlgExportImages: 'Ekspor gambar ke folder',
    dlgExtract: 'Ekstrak halaman sebagai PDF',
    dlgInsert: 'Pilih PDF untuk diimpor',
    dlgSplit: 'Pisahkan PDF ke folder',
    dlgMerge: 'Pilih PDF untuk digabung',
    dlgMergeSave: 'Simpan PDF gabungan sebagai',
    dlgMergePages: 'Simpan halaman gabungan sebagai',
    dlgReplace: 'Pilih PDF pengganti',
    dlgSplitPages: 'Simpan halaman terpisah sebagai',
    dlgRedactCopy: 'Simpan Salinan Teredaksi Sebagai',
    filterPdf: 'Dokumen PDF',
    closeUnsavedMsg: 'PDF ini memiliki perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  ru: {
    dlgExportImages: 'Экспорт изображений в папку',
    dlgExtract: 'Извлечь страницы в PDF',
    dlgInsert: 'Выберите PDF для импорта',
    dlgSplit: 'Разделить PDF в папку',
    dlgMerge: 'Выберите PDF для объединения',
    dlgMergeSave: 'Сохранить объединённый PDF как',
    dlgMergePages: 'Сохранить объединённые страницы как',
    dlgReplace: 'Выберите PDF для замены',
    dlgSplitPages: 'Сохранить разделённые страницы как',
    dlgRedactCopy: 'Сохранить затемнённую копию как',
    filterPdf: 'Документы PDF',
    closeUnsavedMsg: 'В этом PDF есть несохранённые изменения.',
    closeUnsavedDetail: 'Сохранить их перед закрытием?',
    btnSave: 'Сохранить',
    btnDontSave: 'Не сохранять',
    btnCancel: 'Отмена',
  },
  ar: {
    dlgExportImages: 'تصدير الصور إلى مجلد',
    dlgExtract: 'استخراج الصفحات كملف PDF',
    dlgInsert: 'اختر PDF للاستيراد',
    dlgSplit: 'تقسيم PDF إلى مجلد',
    dlgMerge: 'اختر ملفات PDF للدمج',
    dlgMergeSave: 'حفظ PDF المدمج باسم',
    dlgMergePages: 'حفظ الصفحات المدمجة باسم',
    dlgReplace: 'اختر PDF بديلاً',
    dlgSplitPages: 'حفظ الصفحات المقسّمة باسم',
    dlgRedactCopy: 'حفظ النسخة المنقّحة باسم',
    filterPdf: 'مستندات PDF',
    closeUnsavedMsg: 'يحتوي هذا الـ PDF على تغييرات غير محفوظة.',
    closeUnsavedDetail: 'هل تريد حفظها قبل الإغلاق؟',
    btnSave: 'حفظ',
    btnDontSave: 'عدم الحفظ',
    btnCancel: 'إلغاء',
  },
  pt: {
    dlgExportImages: 'Exportar imagens para pasta',
    dlgExtract: 'Extrair páginas como PDF',
    dlgInsert: 'Escolher um PDF para importar',
    dlgSplit: 'Dividir PDF em uma pasta',
    dlgMerge: 'Escolher PDFs para mesclar',
    dlgMergeSave: 'Salvar PDF mesclado como',
    dlgMergePages: 'Salvar páginas combinadas como',
    dlgReplace: 'Escolher um PDF de substituição',
    dlgSplitPages: 'Salvar páginas divididas como',
    dlgRedactCopy: 'Salvar cópia censurada como',
    filterPdf: 'Documentos PDF',
    closeUnsavedMsg: 'Este PDF tem alterações não salvas.',
    closeUnsavedDetail: 'Deseja salvá-las antes de fechar?',
    btnSave: 'Salvar',
    btnDontSave: 'Não Salvar',
    btnCancel: 'Cancelar',
  },
  it: {
    dlgExportImages: 'Esporta immagini in una cartella',
    dlgExtract: 'Estrai pagine come PDF',
    dlgInsert: 'Scegli un PDF da importare',
    dlgSplit: 'Dividi il PDF in una cartella',
    dlgMerge: 'Scegli i PDF da unire',
    dlgMergeSave: 'Salva il PDF unito come',
    dlgMergePages: 'Salva le pagine combinate come',
    dlgReplace: 'Scegli un PDF sostitutivo',
    dlgSplitPages: 'Salva le pagine divise come',
    dlgRedactCopy: 'Salva copia oscurata con nome',
    filterPdf: 'Documenti PDF',
    closeUnsavedMsg: 'Questo PDF contiene modifiche non salvate.',
    closeUnsavedDetail: 'Vuoi salvarle prima di chiudere?',
    btnSave: 'Salva',
    btnDontSave: 'Non salvare',
    btnCancel: 'Annulla',
  },
  pl: {
    dlgExportImages: 'Eksportuj obrazy do folderu',
    dlgExtract: 'Wyodrębnij strony jako PDF',
    dlgInsert: 'Wybierz PDF do zaimportowania',
    dlgSplit: 'Podziel PDF do folderu',
    dlgMerge: 'Wybierz pliki PDF do scalenia',
    dlgMergeSave: 'Zapisz scalony PDF jako',
    dlgMergePages: 'Zapisz scalone strony jako',
    dlgReplace: 'Wybierz PDF zastępczy',
    dlgSplitPages: 'Zapisz podzielone strony jako',
    dlgRedactCopy: 'Zapisz zaczernioną kopię jako',
    filterPdf: 'Dokumenty PDF',
    closeUnsavedMsg: 'Ten PDF ma niezapisane zmiany.',
    closeUnsavedDetail: 'Czy zapisać je przed zamknięciem?',
    btnSave: 'Zapisz',
    btnDontSave: 'Nie zapisuj',
    btnCancel: 'Anuluj',
  },
  cs: {
    dlgExportImages: 'Exportovat obrázky do složky',
    dlgExtract: 'Extrahovat stránky jako PDF',
    dlgInsert: 'Vyberte PDF k importu',
    dlgSplit: 'Rozdělit PDF do složky',
    dlgMerge: 'Vyberte soubory PDF ke sloučení',
    dlgMergeSave: 'Uložit sloučený PDF jako',
    dlgMergePages: 'Uložit sloučené stránky jako',
    dlgReplace: 'Vyberte náhradní PDF',
    dlgSplitPages: 'Uložit rozdělené stránky jako',
    dlgRedactCopy: 'Uložit začerněnou kopii jako',
    filterPdf: 'Dokumenty PDF',
    closeUnsavedMsg: 'Tento PDF obsahuje neuložené změny.',
    closeUnsavedDetail: 'Chcete je před zavřením uložit?',
    btnSave: 'Uložit',
    btnDontSave: 'Neukládat',
    btnCancel: 'Zrušit',
  },
  nl: {
    dlgExportImages: 'Afbeeldingen naar map exporteren',
    dlgExtract: "Pagina's extraheren als PDF",
    dlgInsert: 'Kies een PDF om te importeren',
    dlgSplit: 'PDF splitsen naar map',
    dlgMerge: "Kies PDF's om samen te voegen",
    dlgMergeSave: 'Samengevoegde PDF opslaan als',
    dlgMergePages: "Gecombineerde pagina's opslaan als",
    dlgReplace: 'Kies een vervangende PDF',
    dlgSplitPages: "Gesplitste pagina's opslaan als",
    dlgRedactCopy: 'Zwartgemaakte kopie opslaan als',
    filterPdf: 'PDF-documenten',
    closeUnsavedMsg: 'Deze PDF bevat niet-opgeslagen wijzigingen.',
    closeUnsavedDetail: 'Wilt u ze opslaan voordat u sluit?',
    btnSave: 'Opslaan',
    btnDontSave: 'Niet opslaan',
    btnCancel: 'Annuleren',
  },
  ms: {
    dlgExportImages: 'Eksport imej ke folder',
    dlgExtract: 'Ekstrak halaman sebagai PDF',
    dlgInsert: 'Pilih PDF untuk diimport',
    dlgSplit: 'Pisahkan PDF ke folder',
    dlgMerge: 'Pilih PDF untuk digabungkan',
    dlgMergeSave: 'Simpan PDF gabungan sebagai',
    dlgMergePages: 'Simpan halaman gabungan sebagai',
    dlgReplace: 'Pilih PDF pengganti',
    dlgSplitPages: 'Simpan halaman dipisah sebagai',
    dlgRedactCopy: 'Simpan Salinan Teredaksi Sebagai',
    filterPdf: 'Dokumen PDF',
    closeUnsavedMsg: 'PDF ini mempunyai perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  he: {
    dlgExportImages: 'ייצוא תמונות לתיקייה',
    dlgExtract: 'חילוץ עמודים כ-PDF',
    dlgInsert: 'בחרו PDF לייבוא',
    dlgSplit: 'פיצול PDF לתיקייה',
    dlgMerge: 'בחרו קובצי PDF למיזוג',
    dlgMergeSave: 'שמירת ה-PDF הממוזג בשם',
    dlgMergePages: 'שמירת העמודים המאוחדים בשם',
    dlgReplace: 'בחרו PDF חלופי',
    dlgSplitPages: 'שמירת העמודים המפוצלים בשם',
    dlgRedactCopy: 'שמירת עותק מושחר בשם',
    filterPdf: 'מסמכי PDF',
    closeUnsavedMsg: 'ב-PDF הזה יש שינויים שלא נשמרו.',
    closeUnsavedDetail: 'האם לשמור אותם לפני הסגירה?',
    btnSave: 'שמירה',
    btnDontSave: 'אל תשמור',
    btnCancel: 'ביטול',
  },
  hi: {
    dlgExportImages: 'चित्र फ़ोल्डर में निर्यात करें',
    dlgExtract: 'पृष्ठों को PDF के रूप में निकालें',
    dlgInsert: 'आयात करने के लिए PDF चुनें',
    dlgSplit: 'PDF को फ़ोल्डर में विभाजित करें',
    dlgMerge: 'मर्ज करने के लिए PDF चुनें',
    dlgMergeSave: 'मर्ज किया गया PDF इस रूप में सहेजें',
    dlgMergePages: 'संयोजित पृष्ठ इस रूप में सहेजें',
    dlgReplace: 'प्रतिस्थापन के लिए PDF चुनें',
    dlgSplitPages: 'विभाजित पृष्ठ इस रूप में सहेजें',
    dlgRedactCopy: 'काला किया गया प्रति इस रूप में सहेजें',
    filterPdf: 'PDF दस्तावेज़',
    closeUnsavedMsg: 'इस PDF में सहेजे नहीं गए परिवर्तन हैं।',
    closeUnsavedDetail: 'क्या बंद करने से पहले उन्हें सहेजना चाहते हैं?',
    btnSave: 'सहेजें',
    btnDontSave: 'न सहेजें',
    btnCancel: 'रद्द करें',
  },
  'zh-TW': {
    dlgExportImages: '匯出圖片到資料夾',
    dlgExtract: '擷取頁面為 PDF',
    dlgInsert: '選擇要匯入的 PDF',
    dlgSplit: '拆分 PDF 到資料夾',
    dlgMerge: '選擇要合併的 PDF',
    dlgMergeSave: '合併 PDF 儲存為',
    dlgMergePages: '合併頁面儲存為',
    dlgReplace: '選擇用於取代的 PDF',
    dlgSplitPages: '拆分頁面儲存為',
    dlgRedactCopy: '儲存塗黑副本為',
    filterPdf: 'PDF 文件',
    closeUnsavedMsg: '此 PDF 有未儲存的變更。',
    closeUnsavedDetail: '關閉前是否儲存？',
    btnSave: '儲存',
    btnDontSave: '不儲存',
    btnCancel: '取消',
  },
})

function isSameRedactionCopyPath(source: string, target: string): boolean {
  const canonical = (path: string) => {
    const absolute = resolve(path)
    try {
      return realpathSync.native(absolute)
    } catch {
      return join(realpathSync.native(dirname(absolute)), basename(absolute))
    }
  }
  if (canonical(source) === canonical(target)) return true
  try {
    const a = statSync(source)
    const b = statSync(target)
    return a.dev === b.dev && a.ino === b.ino
  } catch {
    return false
  }
}
type DlgKey =
  | 'dlgExportImages'
  | 'dlgExtract'
  | 'dlgInsert'
  | 'dlgSplit'
  | 'dlgMerge'
  | 'dlgMergeSave'
  | 'dlgMergePages'
  | 'dlgReplace'
  | 'dlgSplitPages'
  | 'dlgRedactCopy'
  | 'filterPdf'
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
  isDocumentOpen?: (path: string) => boolean

  createDocument?: (request: CreateDocumentRequest) => Promise<CreateDocumentResult>
}

let runtime: RuntimePaths = { preloadPath: '' }

export function configurePdfRuntime(paths: RuntimePaths): void {
  runtime = paths
}

const MAX_CREATE_DOCUMENT_TITLE_CHARS = 200
const MAX_CREATE_DOCUMENT_CONTENT_CHARS = 2_000_000

function parseCreateDocumentRequest(request: unknown): CreateDocumentRequest | null {
  if (!request || typeof request !== 'object') return null
  const { type, title, content } = request as Record<string, unknown>
  if (type !== 'docx' && type !== 'pdf' && type !== 'md') return null
  if (
    typeof title !== 'string' ||
    title.trim() === '' ||
    title.length > MAX_CREATE_DOCUMENT_TITLE_CHARS
  )
    return null
  if (
    typeof content !== 'string' ||
    content.trim() === '' ||
    content.length > MAX_CREATE_DOCUMENT_CONTENT_CHARS
  )
    return null
  return { type, title: title.trim(), content }
}

function sanitizeGeneratedDocumentTitle(title: string): string {
  const cleaned = title
    // eslint-disable-next-line no-control-regex -- generated file names must reject controls
    .replace(/[/\\:*?"<>|\u0000-\u001f]/g, '_')
    .trim()
    .slice(0, 80)
    .trim()
  return cleaned && cleaned !== '.' && cleaned !== '..' ? cleaned : 'Untitled'
}

function uniqueGeneratedTextPath(dir: string, title: string, ext: 'md' | 'html'): string {
  const stem = sanitizeGeneratedDocumentTitle(title)
  let candidate = join(dir, `${stem}.${ext}`)
  for (let i = 2; existsSync(candidate); i += 1) candidate = join(dir, `${stem}-${i}.${ext}`)
  return candidate
}

async function createStandaloneDocument(
  request: CreateDocumentRequest,
): Promise<CreateDocumentResult> {
  if (request.type === 'docx') {
    return {
      ok: false,
      error: 'Creating DOCX files requires the Neuprose shell or Docs app.',
    }
  }
  const title = sanitizeGeneratedDocumentTitle(request.title)
  try {
    if (request.type === 'pdf') {
      const bytes = await printHtmlToPdf(
        buildPrintableHtml(title, request.content),
        () =>
          new BrowserWindow({ show: false, webPreferences: { sandbox: true, javascript: false } }),
      )
      const path = uniqueGeneratedPdfPath(configuredDefaultSaveDir(app), `${title}.pdf`)
      await writeFile(path, bytes)
      openGeneratedPdf(path)
      return { ok: true, path }
    }

    const path = uniqueGeneratedTextPath(configuredDefaultSaveDir(app), title, request.type)
    await writeFile(path, request.content, 'utf8')
    shell.showItemInFolder(path)
    return { ok: true, path }
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) }
  }
}

function openGeneratedPdf(path: string): void {
  try {
    if (runtime.openGeneratedPath?.(path)) return
  } catch (err) {

    console.warn('[pdf] Failed to open generated PDF:', err)
  }

  shell.showItemInFolder(path)
}

const openPathByWc = new Map<number, string>()
export function pdfFilePath(webContentsId: number): string | undefined { return openPathByWc.get(webContentsId) }

const allowedByWc = new Map<number, Set<string>>()
const nativeSourcesByWc = new Map<number, PdfNativeSourceVersions>()
const nativeGuiSavesByWc = new Map<number, Map<string, () => void>>()
function nativeSources(wcId: number): PdfNativeSourceVersions {
  let sources = nativeSourcesByWc.get(wcId)
  if (!sources) {
    sources = new PdfNativeSourceVersions()
    nativeSourcesByWc.set(wcId, sources)
  }
  return sources
}

async function nativePdfReadSource(wcId: number, path: string, sourceSha256: unknown): Promise<Uint8Array> {
  if (sourceSha256 === undefined) return new Uint8Array(await readFile(path))
  if (typeof sourceSha256 !== 'string') throw new Error('INVALID_ARGUMENT: PDF native source version must be a SHA-256 string')
  return nativeSources(wcId).source(path, sourceSha256)
}
function releasePdfGuiSave(wcId: number, token: string): void {
  const saves = nativeGuiSavesByWc.get(wcId)
  saves?.get(token)?.()
  saves?.delete(token)
  if (saves?.size === 0) nativeGuiSavesByWc.delete(wcId)
}
function releasePdfGuiSaves(wcId: number): void {
  for (const release of nativeGuiSavesByWc.get(wcId)?.values() ?? []) release()
  nativeGuiSavesByWc.delete(wcId)
}
function reservePdfGuiSave(wcId: number, path: string, target: string): string {
  const token = randomUUID(),
    releases: (() => void)[] = [],
    seen = new Set<string>()
  try {
    for (const candidate of [path, target]) {
      const key = process.platform === 'win32' ? resolve(candidate).toLowerCase() : resolve(candidate)
      if (seen.has(key)) continue
      seen.add(key)
      releases.push(reserveNativeDocumentSave(candidate, `pdf-gui:${wcId}:${token}`))
    }
  } catch (error) {
    for (const release of releases.reverse()) release()
    throw error
  }
  const saves = nativeGuiSavesByWc.get(wcId) ?? new Map<string, () => void>()
  saves.set(token, () => {
    for (const release of releases) release()
  })
  nativeGuiSavesByWc.set(wcId, saves)
  return token
}

export function preparePdfAgentSave(
  contents: WebContents,
  capture: AgentNativeSaveCapture,
  signal: AbortSignal,
): Promise<PreparedAgentNativeSave> {
  const wcId = contents.id,
    sources = nativeSources(wcId)
  return preparePdfNativeSave(
    {
      owner: `pdf-agent:${wcId}`,
      path: () => openPathByWc.get(wcId),
      allowed: (path) => allowedByWc.get(wcId)?.has(path) === true,
      baseline: () => sources.baseline(),
      source: (path, sha256) => sources.source(path, sha256),
      rememberSerialized: (path, bytes) => sources.rememberSerialized(path, bytes),
      closed: () => contents.isDestroyed(),
      commitBaseline: (path, sha256) => sources.commit(path, sha256),
      stage: async (input) =>
        (await callAgentWorkspace(contents, 'save-stage', { save: input })).value,
    },
    capture,
    signal,
  )
}

const dirtyByWc = new Set<number>()
const closeSaveWaiters = new RendererSaveQueue()
const saveAsWaiters = new RendererSaveQueue()

type PdfSaveAsTarget = { path: string; beforeCommit?: () => void; exclusive?: boolean }
const saveAsTargetByWc = new Map<number, PdfSaveAsTarget>()

const redactionPathByWc = new Map<number, string>()
const redactionFlows = new Set<number>()

let pdfRedactionSavedHook: ((wc: WebContents, path: string) => void) | null = null

export function setPdfRedactionSavedHook(hook: (wc: WebContents, path: string) => void): void {
  pdfRedactionSavedHook = hook
}

export function pdfIsDirty(webContentsId: number): boolean {
  return dirtyByWc.has(webContentsId)
}

export function clearPdfDirty(webContentsId: number): void {
  dirtyByWc.delete(webContentsId)
}

const untitledPdfPaths = new Set<string>()

let pdfRenamedHook: ((wc: WebContents, oldPath: string, newPath: string) => void) | null = null

export function markPdfUntitledPath(path: string): void {
  untitledPdfPaths.add(path)
}

export function pdfFileRenamed(contents: WebContents, oldPath: string, newPath: string): void {
  const wcId = contents.id
  nativeSourcesByWc.get(wcId)?.rename(oldPath, newPath)
  if (openPathByWc.get(wcId) === oldPath) openPathByWc.set(wcId, newPath)
  if (redactionPathByWc.get(wcId) === oldPath) redactionPathByWc.set(wcId, newPath)
  const allowed = allowedByWc.get(wcId)
  if (allowed?.has(oldPath)) allowed.add(newPath)
  const saveAs = saveAsTargetByWc.get(wcId)
  if (saveAs?.path === oldPath && !saveAs.beforeCommit) saveAsTargetByWc.set(wcId, { path: newPath })
  if (untitledPdfPaths.delete(oldPath)) untitledPdfPaths.add(newPath)
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.fileRenamed, newPath)
}

export function setPdfRenamedHook(
  hook: (wc: WebContents, oldPath: string, newPath: string) => void,
): void {
  pdfRenamedHook = hook
}

function sanitizeAutoRenameBase(raw: string): string | null {
  const cleaned = raw
    // eslint-disable-next-line no-control-regex -- stripping control chars is the point here
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^\.+|\.+$/g, '')
    .trim()
  if (!cleaned) return null

  const safe = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i.test(cleaned) ? cleaned + '_' : cleaned
  return safe.length > 40 ? safe.slice(0, 40).trim() : safe
}

export type NoClobberMoveResult = 'moved' | 'occupied' | 'failed'

export interface NoClobberFileOps {
  link(source: string, target: string): void
  copyExclusive(source: string, target: string): void
  unlink(path: string): void
  identity(path: string): string
  readSource(path: string): Buffer
  matchesSource(path: string, bytes: Buffer): boolean
  restoreSource(path: string, bytes: Buffer): void
}

const defaultNoClobberFileOps: NoClobberFileOps = {
  link: linkSync,
  copyExclusive: (source, target) => copyFileSync(source, target, constants.COPYFILE_EXCL),
  unlink: unlinkSync,
  identity: (path) => {
    const stats = statSync(path, { bigint: true })
    return `${stats.dev}:${stats.ino}`
  },
  readSource: (path) => readFileSync(path),
  matchesSource: (path, bytes) => readFileSync(path).equals(bytes),
  restoreSource: (path, bytes) => writeFileSync(path, bytes, { flag: 'wx', flush: true }),
}

function fileErrorCode(error: unknown): string | undefined {
  return error && typeof error === 'object' && 'code' in error
    ? String((error as NodeJS.ErrnoException).code)
    : undefined
}

const LINK_COPY_FALLBACK_CODES = new Set(['ENOSYS', 'ENOTSUP', 'EOPNOTSUPP', 'EPERM', 'EXDEV'])

export function movePdfFileNoClobber(
  source: string,
  target: string,
  overrides: Partial<NoClobberFileOps> = {},
): NoClobberMoveResult {
  const ops = { ...defaultNoClobberFileOps, ...overrides }
  let sourceBytes: Buffer
  try {
    sourceBytes = ops.readSource(source)
  } catch {
    return 'failed'
  }
  try {
    ops.link(source, target)
  } catch (linkError) {
    const code = fileErrorCode(linkError)
    if (code === 'EEXIST') return 'occupied'
    if (!code || !LINK_COPY_FALLBACK_CODES.has(code)) return 'failed'
    try {
      ops.copyExclusive(source, target)
    } catch (copyError) {
      return fileErrorCode(copyError) === 'EEXIST' ? 'occupied' : 'failed'
    }
  }

  let createdIdentity: string
  try {
    createdIdentity = ops.identity(target)
  } catch {

    return 'failed'
  }

  try {
    ops.unlink(source)
  } catch {
    try {
      if (ops.identity(target) === createdIdentity && ops.matchesSource(target, sourceBytes)) {
        ops.unlink(target)
      }
    } catch {

    }
    return 'failed'
  }

  try {
    if (ops.identity(target) === createdIdentity && ops.matchesSource(target, sourceBytes)) {
      return 'moved'
    }
  } catch {

  }

  try {
    ops.restoreSource(source, sourceBytes)
  } catch {

  }
  return 'failed'
}

export async function requestPdfClose(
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
  if (response === 1) return true
  return await requestRendererSave(contents, true)
}

function requestRendererSave(contents: WebContents, flushAll: boolean): Promise<boolean> {
  return closeSaveWaiters.request(contents.id, flushAll ? 'flushAll' : 'save', () => contents.send(PDF_CHANNELS.closeSaveRequest, { flushAll }))
}

export function flushPdfSave(contents: WebContents, flushAll = false): Promise<boolean> {
  if (contents.isDestroyed() || !dirtyByWc.has(contents.id)) return Promise.resolve(true)
  return requestRendererSave(contents, flushAll)
}

export function sendPdfPrintRequest(contents: WebContents): void {
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.printRequest)
}

export function setPdfSaveAsInFlight(contents: WebContents, inFlight: boolean): void {
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.saveAsFlow, inFlight)
}

export function requestPdfSaveAs(
  contents: WebContents, targetPath: string, beforeCommit?: () => void, options?: { exclusive?: boolean },
): Promise<boolean> {
  if (contents.isDestroyed()) return Promise.resolve(false)
  const wcId = contents.id
  return saveAsWaiters.request(wcId, targetPath, () => {
    saveAsTargetByWc.set(wcId, { path: targetPath, beforeCommit, exclusive: options?.exclusive })
    contents.send(PDF_CHANNELS.saveAsRequest, targetPath)
  }, () => saveAsTargetByWc.delete(wcId))
}

const signaturesPath = () => join(app.getPath('userData'), 'pdf-signatures.json')

let signatureQueue: Promise<unknown> = Promise.resolve()
function withSignatures(
  op: (list: SavedSignature[]) => Promise<SavedSignature[]>,
): Promise<SavedSignature[]> {
  const next = signatureQueue
    .catch(() => undefined)
    .then(async () => op(await loadSignatures(signaturesPath())))
  signatureQueue = next
  return next
}

let ipcRegistered = false

export interface MergeInputIo {
  stat(path: string): Promise<{ size: number }>
  readFile(path: string): Promise<Uint8Array>
}

export const MAX_MERGE_TOTAL_BYTES = 1_073_741_824

export async function readMergeInputs(
  basePath: string,
  pickedPaths: readonly string[],
  io: MergeInputIo = { stat: (p) => stat(p), readFile: (p) => readFile(p) },
): Promise<{ base: Uint8Array; others: Uint8Array[] }> {

  const asMb = (bytes: number): number => Math.round(bytes / (1024 * 1024))
  let totalBytes = 0
  for (const input of [basePath, ...pickedPaths]) {
    totalBytes += (await io.stat(input)).size
    if (totalBytes > MAX_MERGE_TOTAL_BYTES) {
      throw new Error(
        `pdf: merge too large — the selected files total ${asMb(totalBytes)} MB, ` +
          `over the ${asMb(MAX_MERGE_TOTAL_BYTES)} MB merge limit`,
      )
    }
  }
  const others: Uint8Array[] = []
  for (const pickedPath of pickedPaths) {
    others.push(new Uint8Array(await io.readFile(pickedPath)))
  }
  return { base: new Uint8Array(await io.readFile(basePath)), others }
}

function registerPdfIpc(): void {
  registerAgentWorkspaceIpc()
  if (ipcRegistered) return
  ipcRegistered = true

  ipcMain.handle(PDF_CHANNELS.consumePending, (e) => openPathByWc.get(e.sender.id) ?? null)

  ipcMain.handle(PDF_CHANNELS.getUsername, (): string => configuredAuthorName(app))

  ipcMain.handle(PDF_CHANNELS.printers, async (e) => {
    const printers = await e.sender.getPrintersAsync()
    return printers.map((p) => ({ name: p.name, displayName: p.displayName || p.name }))
  })

  ipcMain.handle(PDF_CHANNELS.print, async (e, job: unknown) => {
    const opts = printJobOptions(job)

    if (process.platform === 'darwin' && opts.silent) {

      const printed = await e.sender.printToPDF(
        printToPdfOptionsFor({
          marginsIn: { top: 0, bottom: 0, left: 0, right: 0 },
          ...(opts.pageSizeIn
            ? { widthIn: opts.pageSizeIn.width, heightIn: opts.pageSizeIn.height }
            : {}),
        }),
      )
      return printPdfViaCups(printed, opts)
    }
    return new Promise<{ ok: boolean; error?: string }>((resolve) => {
      e.sender.print({ margins: { marginType: 'none' }, ...opts }, (success, failureReason) => {
        resolve(printOutcome(success, failureReason, opts.silent))
      })
    })
  })

  ipcMain.handle(PDF_CHANNELS.printFile, async (e, request: unknown) => {
    if (typeof request !== 'object' || request === null) {
      throw new Error('pdf: malformed print-file request')
    }
    const req = request as Record<string, unknown>
    if (typeof req.path !== 'string' || !allowedByWc.get(e.sender.id)?.has(req.path)) {
      throw new Error('pdf: path not granted to this view')
    }
    const opts = printJobOptions(req)

    const pages = validPrintPages(req.pages)
    return printFileViaCups(req.path, opts, pages)
  })

  ipcMain.handle(PDF_CHANNELS.readFile, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    const buf = await readFile(path)
    if (path === openPathByWc.get(e.sender.id)) await requireAgentWorkspaceFence(e.sender)
    return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength)
  })

  ipcMain.handle(
    PDF_CHANNELS.readFileChunk,
    async (e, path: unknown, start: unknown, end: unknown, nativeOpen?: unknown) => {

      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        throw new Error('pdf: path not granted to this view')
      }
      const from = typeof start === 'number' && Number.isInteger(start) && start >= 0 ? start : -1
      const to = typeof end === 'number' && Number.isInteger(end) && end >= from ? end : -1
      if (from < 0 || to < 0 || to - from > PDF_READ_CHUNK_BYTES) {
        throw new Error('pdf: invalid chunk range')
      }
      if (from === 0 && nativeOpen === true && path === openPathByWc.get(e.sender.id)) await requireAgentWorkspaceFence(e.sender)
      if (from === 0 && nativeOpen === true && path === openPathByWc.get(e.sender.id))
        nativeSources(e.sender.id).rememberOpened(path, new Uint8Array(readFileSync(path)))
      const handle = await open(path, 'r')
      try {
        const length = to - from
        const buf = Buffer.alloc(length)
        const { bytesRead } = await handle.read(buf, 0, length, from)
        const fileSize = (await handle.stat()).size
        return { data: new Uint8Array(buf.subarray(0, bytesRead)), fileSize }
      } finally {
        await handle.close()
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.printerOptions, async (_e, queue: unknown) => {
    if (typeof queue !== 'string' || !/^[A-Za-z0-9_.+-]{1,128}$/.test(queue)) return []
    const groups = await queryPrinterOptions(queue)
    return groups.filter((g) => DRIVER_OPTION_NAMES.includes(g.name))
  })

  ipcMain.handle(PDF_CHANNELS.decryptPdf, async (_e, bytes: unknown, password: unknown) => {
    if (!(bytes instanceof Uint8Array) || typeof password !== 'string') {
      return { ok: false as const, reason: 'pdf: malformed decrypt request' }
    }
    try {
      const opened = await decryptDocument(bytes, password)
      return {
        ok: true as const,
        bytes: opened.bytes,
        permissions: opened.permissions,
        neededPassword: opened.neededPassword,
        unlockedAs: opened.unlockedAs,
      }
    } catch (err) {
      if (err instanceof WrongPasswordError) return { ok: false as const, reason: 'wrong-password' }
      if (err instanceof CertificateEncryptionError) {
        return { ok: false as const, reason: 'certificate-encryption' }
      }
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(
    PDF_CHANNELS.createDocument,
    async (e, request: unknown): Promise<CreateDocumentResult> => {
      if (!allowedByWc.has(e.sender.id)) {
        return { ok: false, error: 'pdf: sender is not a registered PDF view' }
      }
      const parsed = parseCreateDocumentRequest(request)
      if (!parsed) return { ok: false, error: 'pdf: invalid create-document request' }
      const create = runtime.createDocument
      if (!create) return { ok: false, error: 'pdf: document creation is unavailable in this host' }
      try {
        return await create(parsed)
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.save, async (e, request: SavePdfRequest): Promise<SavePdfResult> => {
    const path = request?.path
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      return { ok: false, error: 'pdf: path not granted to this view' }
    }

    const target = typeof request.targetPath === 'string' ? request.targetPath : path
    const saveAs = request.targetPath !== undefined ? saveAsTargetByWc.get(e.sender.id) : undefined
    if (target !== path && saveAs?.path !== target) {
      return { ok: false, error: 'pdf: target path not granted to this view' }
    }
    if (request.redactions !== undefined) {
      let regions
      try {
        regions = validateRedactionRegions(request.redactions)
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
      if (
        isSameRedactionCopyPath(path, target) &&
        !(
          target === path &&
          redactionPathByWc.get(e.sender.id) === path &&
          saveAs?.path === path
        )
      ) {
        return { ok: false, error: 'pdf: permanent redaction requires Save As copy' }
      }

      if (
        request.markups.length ||
        request.annotDeletes?.length ||
        request.drawings.length ||
        request.noteEdits?.length ||
        request.formValues.length ||
        request.stamps.length ||
        request.textEdits?.length ||
        request.textInserts?.length ||
        request.imageEdits?.length ||
        request.rotations?.length ||
        request.deletedPages?.length ||
        request.pageOrder?.length ||
        request.metadata
      ) {
        return { ok: false, error: 'pdf: save other pending edits before applying redactions' }
      }
      request = { ...request, redactions: regions }
    }
    const normalSamePath = target === path && request.redactions === undefined
    const ownerFrame = e.sender.mainFrame,
      ownerGrants = allowedByWc.get(e.sender.id),
      ownerSource = nativeSourcesByWc.get(e.sender.id)
    let nativeSaveToken: string | undefined
    let committed = false
    try {
      nativeSaveToken = reservePdfGuiSave(e.sender.id, path, target)
      const assertGuiSaveCurrent = () => {
        if (!normalSamePath && !saveAs?.beforeCommit) return
        if (saveAs?.beforeCommit && (saveAs.path !== target || saveAsTargetByWc.get(e.sender.id) !== saveAs))
          throw new Error('WRITE_EPOCH_REVOKED: The PDF Save As authorization changed')
        if (
          e.sender.isDestroyed() ||
          e.sender.mainFrame !== ownerFrame ||
          openPathByWc.get(e.sender.id) !== path ||
          allowedByWc.get(e.sender.id) !== ownerGrants ||
          !ownerGrants?.has(path) ||
          nativeSourcesByWc.get(e.sender.id) !== ownerSource ||
          !nativeGuiSavesByWc.get(e.sender.id)?.has(nativeSaveToken!)
        )
          throw new Error('WRITE_EPOCH_REVOKED: The PDF save view or opened document changed')
      }
      if (request.sourceSha256 !== undefined) {
        const sources = nativeSources(e.sender.id),
          baseline = sources.baseline()
        const assertBaseline = () => {
          if (!baseline || baseline.path !== path || openPathByWc.get(e.sender.id) !== path ||
            !allowedByWc.get(e.sender.id)?.has(path))
            throw new Error('SAVE_CONFLICT: The PDF save path or opened baseline changed')
          if (sources.baseline()?.sha256 !== baseline.sha256 ||
            pdfSourceSha256(new Uint8Array(readFileSync(path))) !== baseline.sha256)
            throw new Error('EXTERNAL_MODIFICATION: The opened PDF changed on disk')
        }
        assertBaseline()
        const prepared = await serializePdfSave(sources.source(path, request.sourceSha256), request, { requireAll: true })
        assertBaseline()
        assertGuiSaveCurrent()
        const commitIdentity = normalSamePath
          ? await prepareNativeSaveIdentity(e.sender, target)
          : undefined
        assertGuiSaveCurrent()
        assertBaseline()
        await writePdfAtomically(target, prepared.bytes, () => {
          assertBaseline()
          assertGuiSaveCurrent()
          saveAs?.beforeCommit?.()
        }, { exclusive: saveAs?.exclusive })
        committed = true
        commitIdentity?.()
      } else if (normalSamePath) {
        const sourceBytes = new Uint8Array(await readFile(path))
        const expectedSourceSha = pdfSourceSha256(sourceBytes)
        const assertSourceCurrent = () => {
          assertGuiSaveCurrent()
          if (pdfSourceSha256(new Uint8Array(readFileSync(path))) !== expectedSourceSha)
            throw new Error('EXTERNAL_MODIFICATION: The opened PDF changed on disk')
        }
        assertSourceCurrent()
        const prepared = await serializePdfSave(sourceBytes, request, { requireAll: true })
        assertSourceCurrent()
        const commitIdentity = await prepareNativeSaveIdentity(e.sender, target)
        assertSourceCurrent()
        await writePdfAtomically(target, prepared.bytes, () => {
          assertSourceCurrent()
          saveAs?.beforeCommit?.()
        }, { exclusive: saveAs?.exclusive })
        committed = true
        commitIdentity()
      } else {
        await savePdfToPath(path, target, request, () => {
          assertGuiSaveCurrent()
          saveAs?.beforeCommit?.()
        }, { exclusive: saveAs?.exclusive })
        committed = true
      }
      if (request.redactions !== undefined) {

        allowedByWc.set(e.sender.id, new Set([target]))
        openPathByWc.set(e.sender.id, target)
        redactionPathByWc.set(e.sender.id, target)
        try {
          pdfRedactionSavedHook?.(e.sender, target)
        } catch (err) {
          console.warn('[pdf] redaction saved hook failed:', err)
        }
      }
      if (target === openPathByWc.get(e.sender.id))
        nativeSources(e.sender.id).rememberOpened(target, new Uint8Array(readFileSync(target)))
      return {
        ok: true,
        nativeSaveToken,
      }
    } catch (err) {
      if (nativeSaveToken) releasePdfGuiSave(e.sender.id, nativeSaveToken)
      return { ok: false, error: err instanceof Error ? err.message : String(err), ...(committed ? { committed: true } : {}) }
    }
  })

  ipcMain.handle(PDF_CHANNELS.releaseNativeSave, (e, token: unknown) => {
    if (typeof token === 'string') releasePdfGuiSave(e.sender.id, token)
  })

  ipcMain.handle(PDF_CHANNELS.requestRedactionCopy, async (e, path: unknown): Promise<boolean> => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) return false
    if (redactionFlows.has(e.sender.id) || saveAsWaiters.has(e.sender.id)) return false
    redactionFlows.add(e.sender.id)
    const base = basename(path).replace(/\.pdf$/i, '')
    setPdfSaveAsInFlight(e.sender, true)
    try {
      if (redactionPathByWc.get(e.sender.id) === path) {
        return await requestPdfSaveAs(e.sender, path)
      }
      const parent = BrowserWindow.fromWebContents(e.sender)
      const options = {
        title: tm('dlgRedactCopy'),
        defaultPath: join(dirname(path), `${base}-redacted.pdf`),
        filters: [{ name: 'PDF', extensions: ['pdf'] }],
      }
      const picked = parent
        ? await dialog.showSaveDialog(parent, options)
        : await dialog.showSaveDialog(options)
      if (picked.canceled || !picked.filePath || isSameRedactionCopyPath(path, picked.filePath))
        return false
      return await requestPdfSaveAs(e.sender, picked.filePath)
    } finally {
      redactionFlows.delete(e.sender.id)
      setPdfSaveAsInFlight(e.sender, false)
    }
  })

  ipcMain.handle(PDF_CHANNELS.pickAttachmentFile, async (e) => {
    if (!allowedByWc.has(e.sender.id)) {
      return { ok: false as const, reason: 'pdf: sender is not a registered PDF view' }
    }
    const win = BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow()
    const picked = await showOpenDialogWithMemory(dialog, win ?? undefined, {
      properties: ['openFile'],
    })
    const file = picked.filePaths[0]
    if (picked.canceled || !file) return { ok: false as const, cancelled: true }
    try {
      const bytes = await readFile(file)
      return {
        ok: true as const,
        name: basename(file),
        bytesBase64: bytes.toString('base64'),
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(
    PDF_CHANNELS.exportAttachment,
    async (e, path: unknown, name: unknown, bytesBase64: unknown) => {
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false as const, reason: 'pdf: path not granted to this view' }
      }
      if (typeof name !== 'string' || typeof bytesBase64 !== 'string') {
        return { ok: false as const, reason: 'pdf: malformed export request' }
      }
      const parent = BrowserWindow.fromWebContents(e.sender)
      const picked = parent
        ? await dialog.showSaveDialog(parent, { defaultPath: join(dirname(path), name) })
        : await dialog.showSaveDialog({ defaultPath: join(dirname(path), name) })
      if (picked.canceled || !picked.filePath) return { ok: false as const, cancelled: true }
      try {
        if (isSameRedactionCopyPath(path, picked.filePath)) {
          return { ok: false as const, reason: 'The export destination cannot be the source PDF.' }
        }
        await writeFile(picked.filePath, Buffer.from(bytesBase64, 'base64'))
        return { ok: true as const, targetPath: picked.filePath }
      } catch (err) {
        return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.exportReviewedWorksheet, async (e, path: string, rows) => {
    if (!allowedByWc.get(e.sender.id)?.has(path)) return { ok: false, reason: 'PDF is no longer open.' }
    const parent = BrowserWindow.fromWebContents(e.sender)
    const options = { defaultPath: join(dirname(path), basename(path).replace(/\.pdf$/i, '') + '.xlsx'), filters: [{ name: 'Excel', extensions: ['xlsx'] }] }
    const picked = parent ? await dialog.showSaveDialog(parent, options) : await dialog.showSaveDialog(options)
    if (picked.canceled || !picked.filePath) return { ok: false, cancelled: true }
    try {
      if (!allowedByWc.get(e.sender.id)?.has(path)) throw new Error('PDF is no longer open.')
      const sheetName = await exportReviewedWorksheet(picked.filePath, rows, runtime.isDocumentOpen)
      return { ok: true, targetPath: picked.filePath, sheetName }
    } catch (error) { return { ok: false, reason: error instanceof Error ? error.message : String(error) } }
  })

  ipcMain.handle(PDF_CHANNELS.isUntitled, (e, path: unknown): boolean => {
    return (
      typeof path === 'string' &&
      !!allowedByWc.get(e.sender.id)?.has(path) &&
      untitledPdfPaths.has(path)
    )
  })

  ipcMain.handle(
    PDF_CHANNELS.autoRename,
    (e, path: unknown, baseName: unknown): PdfAutoRenameResult => {
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { renamed: false }
      }

      if (!untitledPdfPaths.has(path)) return { renamed: false }
      if (typeof baseName !== 'string') return { renamed: false }
      const base = sanitizeAutoRenameBase(baseName)
      if (!base) return { renamed: false }
      const dir = dirname(path)

      let target: string | null = null
      for (let suffix = 1; suffix <= 10_000; suffix++) {
        const candidate = join(dir, suffix === 1 ? `${base}.pdf` : `${base}-${suffix}.pdf`)
        if (candidate === path) return { renamed: false }
        const result = movePdfFileNoClobber(path, candidate)
        if (result === 'moved') {
          target = candidate
          break
        }
        if (result === 'failed') {
          console.warn('[pdf] auto-rename failed')
          return { renamed: false }
        }
      }
      if (!target) return { renamed: false }

      allowedByWc.set(e.sender.id, new Set([target]))
      if (openPathByWc.get(e.sender.id) === path) openPathByWc.set(e.sender.id, target)
      nativeSourcesByWc.get(e.sender.id)?.rename(path, target)
      untitledPdfPaths.delete(path)
      try {
        pdfRenamedHook?.(e.sender, path, target)
      } catch (err) {

        console.warn('[pdf] auto-rename hook failed:', err)
      }
      return { renamed: true, path: target, name: basename(target) }
    },
  )

  ipcMain.handle(PDF_CHANNELS.listPageImages, async (e, path: unknown, sourceSha256?: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }

    const { listPageImages } = await import('./image-edit')
    return listPageImages(await nativePdfReadSource(e.sender.id, path, sourceSha256))
  })

  ipcMain.handle(PDF_CHANNELS.listStaticFormFills, async (e, path: unknown, sourceSha256?: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    return readStaticFormFills(await nativePdfReadSource(e.sender.id, path, sourceSha256))
  })

  ipcMain.handle(PDF_CHANNELS.ocrPage, async (_e, png: unknown) => {

    if (typeof png !== 'string' || png.length === 0 || png.length > 64 * 1024 * 1024) return []
    const { ocrPagePng } = await import('./ocr')
    return ocrPagePng(png)
  })

  ipcMain.handle(
    PDF_CHANNELS.pageImagePng,
    async (
      e,
      request: {
        path: string
        sourceSha256?: string
        pageIndex: number
        rect: [number, number, number, number]
        scale?: number
      },
    ) => {
      const { path, sourceSha256, pageIndex, rect, scale } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        typeof pageIndex !== 'number' ||
        !Array.isArray(rect)
      ) {
        throw new Error('pdf: path not granted to this view')
      }
      const { renderImagePng } = await import('./image-edit')
      return renderImagePng(
        await nativePdfReadSource(e.sender.id, path, sourceSha256),
        pageIndex,
        rect,
        typeof scale === 'number' && Number.isFinite(scale) ? scale : 1,
      )
    },
  )

  ipcMain.handle(PDF_CHANNELS.livePreviewBytes, async (e, request: SavePdfRequest) => {
    const id = e.sender.id
    const assertBound = () => {
      if (typeof request?.sourceSha256 !== 'string' || request.path !== openPathByWc.get(id) ||
          !allowedByWc.get(id)?.has(request.path) || request.targetPath || request.redactions !== undefined)
        throw new Error('CAPABILITY_DENIED: Preview requires the bound in-memory PDF source')
    }
    assertBound()
    // 只序列化绑定窗口的内存副本，不保存文件，也不更新打开文档的基线。
    const bytes = nativeSources(id).source(request.path, request.sourceSha256!)
    const result = await serializePdfSave(bytes, request)
    assertBound()
    if (result.skippedTextEdits.length || result.skippedTextInserts.length || result.skippedImageEdits.length)
      throw new Error('DOCUMENT_NOT_READY: Cannot represent every pending edit in the PDF preview')
    return result.bytes
  })
  ipcMain.handle(PDF_CHANNELS.pagePreviewPng, async (e, request: PagePreviewRequest) => {
    const { path, sourceSha256, pageIndex, excludeRects, excludeAnnots, excludeText, clip, pxWidth, rotate } =
      request ?? {}
    if (
      typeof path !== 'string' ||
      !allowedByWc.get(e.sender.id)?.has(path) ||
      typeof pageIndex !== 'number' ||
      !Array.isArray(excludeRects) ||
      (excludeAnnots !== undefined && !Array.isArray(excludeAnnots)) ||
      (excludeText !== undefined && !Array.isArray(excludeText)) ||
      typeof clip !== 'object' ||
      typeof pxWidth !== 'number' ||
      typeof rotate !== 'number'
    ) {
      throw new Error('pdf: path not granted to this view')
    }
    const { renderPagePreviewPng } = await import('./image-edit')
    return renderPagePreviewPng(await nativePdfReadSource(e.sender.id, path, sourceSha256), {
      pageIndex,
      excludeRects,
      excludeAnnots,
      excludeText,
      clip,
      pxWidth,
      rotate,
    })
  })

  ipcMain.handle(
    PDF_CHANNELS.validateTextEdits,
    async (e, request: ValidateTextEditsRequest): Promise<TextEditValidation[]> => {
      const { path, sourceSha256, edits } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(edits)
      ) {
        throw new Error('pdf: path not granted to this view')
      }

      const { validateTextEdits } = await import('./text-edit')
      return validateTextEdits(await nativePdfReadSource(e.sender.id, path, sourceSha256), edits)
    },
  )

  ipcMain.handle(PDF_CHANNELS.listEditFonts, async (): Promise<string[]> => {
    const { listEditFonts } = await import('./text-edit')
    return listEditFonts()
  })

  ipcMain.handle(
    PDF_CHANNELS.canDrawText,
    async (_e, text: unknown, font: unknown, bold: unknown, italic: unknown): Promise<boolean> => {
      if (typeof text !== 'string') return false
      const { canDrawText } = await import('./text-edit')
      return canDrawText(
        text,
        typeof font === 'string' ? font : undefined,
        bold === true,
        italic === true,
      )
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.extractPages,
    async (e, request: ExtractPagesRequest): Promise<ExtractPagesResult> => {
      const { path, pages, suggestedName } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(pages)
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        const bytes = await extractPagesBytes(new Uint8Array(await readFile(path)), pages)
        const targetPath = uniqueGeneratedPdfPath(
          configuredDefaultSaveDir(app),
          String(suggestedName || 'pages.pdf'),
        )
        await writeFile(targetPath, bytes)
        openGeneratedPdf(targetPath)
        return { ok: true, savedPath: targetPath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.insertPdf,
    async (e, request: InsertPdfRequest): Promise<InsertPdfResult> => {
      const { path, afterPageIndex } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgInsert'),
        filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        properties: ['openFile'],
      })
      const other = picked.filePaths[0]
      if (picked.canceled || !other) return { ok: true, canceled: true }
      try {
        const { merged, count } = await insertPdfBytes(
          new Uint8Array(await readFile(path)),
          new Uint8Array(await readFile(other)),
          typeof afterPageIndex === 'number' ? afterPageIndex : -1,
        )
        await writePdfAtomically(path, merged)
        return { ok: true, insertedCount: count }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.ocrReview, async (e, path, sha, change) => {
    const baseline = nativeSources(e.sender.id).baseline()
    if (!baseline || baseline.path !== path || baseline.sha256 !== sha ||
        !allowedByWc.get(e.sender.id)?.has(path) || openPathByWc.get(e.sender.id) !== path)
      throw new Error('EXTERNAL_MODIFICATION')
    const userData = app.getPath('userData')
    if (change === undefined) return readPdfOcrReviews(userData, path, sha)
    if (!change || typeof change !== 'object' || typeof change.expectedRevision !== 'string' ||
        pdfSourceSha256(new Uint8Array(await readFile(path))) !== sha || openPathByWc.get(e.sender.id) !== path)
      throw new Error('EXTERNAL_MODIFICATION')
    return 'id' in change
      ? writePdfRegionReview(userData, path, sha, change.id, change.region, change.expectedRevision)
      : writePdfOcrReview(userData, path, sha, change.page, change.text, change.expectedRevision)
  })
  ipcMain.handle(PDF_CHANNELS.compareReadPdf, async (e) => {
    if (!allowedByWc.has(e.sender.id)) {
      return { ok: false as const, reason: 'pdf: sender is not a registered PDF view' }
    }
    const win = BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow()
    const picked = await showOpenDialogWithMemory(dialog, win ?? undefined, {
      filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
      properties: ['openFile'],
    })
    const file = picked.filePaths[0]
    if (picked.canceled || !file) return { ok: false as const, canceled: true }
    try {
      const text = await readPdfText(new Uint8Array(await readFile(file)))
      return {
        ok: true as const,
        name: basename(file),
        pageCount: text.pageCount,
        pages: text.pages.map((page) => page.text),
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(PDF_CHANNELS.compareReadOpen, async (e, path: unknown, password: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      return { ok: false as const, reason: 'pdf: path not granted to this view' }
    }
    try {
      const text = await readPdfText(new Uint8Array(await readFile(path)), {
        password: typeof password === 'string' ? password : undefined,
      })
      return {
        ok: true as const,
        name: basename(path),
        pageCount: text.pageCount,
        pages: text.pages.map((page) => page.text),
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(PDF_CHANNELS.reduceFileSize, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      return { ok: false as const, reason: 'pdf: path not granted to this view' }
    }
    const parent = BrowserWindow.fromWebContents(e.sender)
    const base = basename(path).replace(/\.pdf$/i, '')

    const filters = [{ name: tm('filterPdf'), extensions: ['pdf'] }]
    const picked = parent
      ? await dialog.showSaveDialog(parent, {
          defaultPath: base + '-small.pdf',
          filters,
        })
      : await dialog.showSaveDialog({ defaultPath: base + '-small.pdf', filters })
    if (picked.canceled || !picked.filePath) return { ok: false as const, canceled: true }
    try {
      const source = new Uint8Array(await readFile(path))
      const doc = await PDFDocument.load(source, { updateMetadata: false })
      const result = shrinkDocument(doc)

      const after = await doc.save({ useObjectStreams: true })
      if (after.length >= source.length) {
        return {
          ok: true as const,
          targetPath: picked.filePath,
          bytesBefore: source.length,
          bytesAfter: after.length,
          streamsRecompressed: result.streamsRecompressed,
          imagesDownsampled: result.imagesDownsampled,
        }
      }
      await writePdfAtomically(picked.filePath, after)
      return {
        ok: true as const,
        targetPath: picked.filePath,
        bytesBefore: source.length,
        bytesAfter: after.length,
        streamsRecompressed: result.streamsRecompressed,
        imagesDownsampled: result.imagesDownsampled,
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(
    PDF_CHANNELS.insertBlankPage,
    async (e, request: InsertBlankPageRequest): Promise<InsertBlankPageResult> => {
      const { path, afterPageIndex } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        const bytes = await insertBlankPageBytes(
          new Uint8Array(await readFile(path)),
          typeof afterPageIndex === 'number' ? afterPageIndex : -1,
        )
        await writePdfAtomically(path, bytes)
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.splitPdf,
    async (e, request: SplitPdfRequest): Promise<SplitPdfResult> => {
      const { path, chunkSize, baseName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgSplit'),
        properties: ['openDirectory', 'createDirectory'],
      })
      const dir = picked.filePaths[0]
      if (picked.canceled || !dir) return { ok: true, canceled: true }
      try {
        const parts = await splitPdfBytes(
          new Uint8Array(await readFile(path)),
          typeof chunkSize === 'number' ? chunkSize : 1,
        )
        const safeBase = String(baseName || 'split').replace(/[/\\:*?"<>|]/g, '_')
        for (const [i, bytes] of parts.entries()) {
          await writeFile(join(dir, `${safeBase}-${i + 1}.pdf`), bytes)
        }

        shell.showItemInFolder(join(dir, `${safeBase}-1.pdf`))
        return { ok: true, savedDir: dir, count: parts.length }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.mergePdf,
    async (e, request: MergePdfRequest): Promise<MergePdfResult> => {
      const { path, suggestedName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgMerge'),
        filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        properties: ['openFile', 'multiSelections'],
      })
      if (picked.canceled || picked.filePaths.length === 0) return { ok: true, canceled: true }
      try {
        const { base, others } = await readMergeInputs(path, picked.filePaths)
        const { merged, appended } = await mergePdfBytes(base, others)
        const targetPath = uniqueGeneratedPdfPath(
          configuredDefaultSaveDir(app),
          String(suggestedName || 'merged.pdf'),
        )
        await writeFile(targetPath, merged)
        openGeneratedPdf(targetPath)
        return { ok: true, savedPath: targetPath, appendedCount: appended }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.mergePages,
    async (e, request: MergePagesRequest): Promise<MergePagesResult> => {
      const { path, perSheet, direction, separator, suggestedName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      if (!Number.isInteger(perSheet) || perSheet < 2 || perSheet > 16) {
        return { ok: false, error: 'pdf: pages-per-sheet must be 2-16' }
      }
      try {
        const bytes = await mergePagesBytes(new Uint8Array(await readFile(path)), {
          perSheet,
          direction: direction === 'horizontal' ? 'horizontal' : 'vertical',
          separator: separator === true,
        })
        const targetPath = uniqueGeneratedPdfPath(
          configuredDefaultSaveDir(app),
          String(suggestedName || 'merged-pages.pdf'),
        )
        await writeFile(targetPath, bytes)
        openGeneratedPdf(targetPath)
        return { ok: true, savedPath: targetPath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.replacePages,
    async (e, request: ReplacePagesRequest): Promise<ReplacePagesResult> => {
      const { path, pages } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(pages) ||
        pages.length === 0
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgReplace'),
        filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        properties: ['openFile'],
      })
      const other = picked.filePaths[0]
      if (picked.canceled || !other) return { ok: true, canceled: true }
      try {
        const { merged, removed, inserted } = await replacePagesBytes(
          new Uint8Array(await readFile(path)),
          new Uint8Array(await readFile(other)),
          pages,
        )
        await writePdfAtomically(path, merged)
        return { ok: true, removed, inserted }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.restoreFile,
    async (e, request: RestoreFileRequest): Promise<RestoreFileResult> => {
      const { path, bytes } = request ?? {}

      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        Object.prototype.toString.call(bytes) !== '[object ArrayBuffer]'
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        await writePdfAtomically(path, new Uint8Array(bytes))
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.setPageSize,
    async (e, request: SetPageSizeRequest): Promise<SetPageSizeResult> => {
      const { path, width, height } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      if (!(Number.isFinite(width) && width > 0 && Number.isFinite(height) && height > 0)) {
        return { ok: false, error: 'pdf: invalid page size' }
      }
      try {
        const bytes = await setPageSizeBytes(new Uint8Array(await readFile(path)), width, height)
        await writePdfAtomically(path, bytes)
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.splitPages,
    async (e, request: SplitPagesRequest): Promise<SplitPagesResult> => {
      const { path, perPage, suggestedName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      if (perPage !== 2 && perPage !== 4 && perPage !== 9) {
        return { ok: false, error: 'pdf: unsupported split grid' }
      }
      try {
        const bytes = await splitPagesBytes(new Uint8Array(await readFile(path)), perPage)
        const targetPath = uniqueGeneratedPdfPath(
          configuredDefaultSaveDir(app),
          String(suggestedName || 'split-pages.pdf'),
        )
        await writeFile(targetPath, bytes)
        openGeneratedPdf(targetPath)
        return { ok: true, savedPath: targetPath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.cropPages,
    async (e, request: CropPagesRequest): Promise<CropPagesResult> => {
      const { path, pages, rect } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(pages) ||
        pages.length === 0 ||
        !rect
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        const bytes = await cropPagesBytes(new Uint8Array(await readFile(path)), pages, rect)
        await writePdfAtomically(path, bytes)
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.exportImages,
    async (e, request: ExportImagesRequest): Promise<ExportImagesResult> => {
      const { images, pageNumbers, baseName } = request ?? {}
      if (!Array.isArray(images) || images.length === 0)
        return { ok: false, error: 'pdf: no images' }
      if (!hasValidExportPageNumbers(pageNumbers, images.length))
        return { ok: false, error: 'pdf: invalid page numbers' }
      const ext = request?.format === 'jpg' ? 'jpg' : 'png'
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgExportImages'),
        properties: ['openDirectory', 'createDirectory'],
      })
      const dir = picked.filePaths[0]
      if (picked.canceled || !dir) return { ok: true, canceled: true }
      try {
        const outputPaths = buildExportImagePaths(dir, baseName, pageNumbers, ext)
        for (const [i, b64] of images.entries()) {
          await writeFile(outputPaths[i]!, Buffer.from(b64, 'base64'))
        }

        shell.showItemInFolder(outputPaths[0]!)
        return { ok: true, savedDir: dir, count: images.length }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.generateImage, (e, op: { prompt?: unknown; aspectRatio?: unknown }) =>
    generateImageTool(
      () => loadElectronAiSettings(join(app.getPath('userData'), 'ai-settings.json')),
      {
        prompt: String(op?.prompt ?? ''),
        aspectRatio: op?.aspectRatio ? String(op.aspectRatio) : undefined,
      },
      {

        mediaRoots: documentMediaRoots(
          openPathByWc.get(e.sender.id),
          join(app.getPath('temp'), 'neuprose-pasted'),
        ),
      },
    ),
  )

  ipcMain.handle(PDF_CHANNELS.listSignatures, () => withSignatures(async (list) => list))

  ipcMain.handle(PDF_CHANNELS.addSignature, (_e, data: unknown) =>
    withSignatures(async (list) => {
      if (!isSignatureData(data)) return list
      const next = addSignature(list, data)
      await saveSignatures(signaturesPath(), next)
      return next
    }),
  )

  ipcMain.handle(PDF_CHANNELS.removeSignature, (_e, id: unknown) =>
    withSignatures(async (list) => {
      if (typeof id !== 'string') return list
      const next = removeSignature(list, id)
      if (next.length !== list.length) await saveSignatures(signaturesPath(), next)
      return next
    }),
  )

  ipcMain.on(PDF_CHANNELS.dirtyChanged, (e, dirty: unknown) => {
    if (dirty === true) dirtyByWc.add(e.sender.id)
    else dirtyByWc.delete(e.sender.id)
  })

  ipcMain.on(PDF_CHANNELS.closeSaveResult, (e, ok: unknown) => {
    closeSaveWaiters.ack(e.sender.id, ok === true)
  })

  ipcMain.on(PDF_CHANNELS.saveAsResult, (e, ok: unknown) => {
    saveAsWaiters.ack(e.sender.id, ok === true)
  })

  ipcMain.removeHandler(PDF_CHANNELS.getLanguage)
  ipcMain.handle(PDF_CHANNELS.getLanguage, () => getUiLang())
}

function grantAndTrack(wc: WebContents, openPath?: string | null): void {
  const wcId = wc.id
  const allowedPaths = new Set<string>()
  allowedByWc.set(wcId, allowedPaths)
  if (openPath && existsSync(openPath)) {
    openPathByWc.set(wcId, openPath)
    allowedPaths.add(openPath)
  }

  wc.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url, { allowedProtocols: ['http:', 'https:', 'mailto:'] })
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })
  wc.once('destroyed', () => {
    releasePdfGuiSaves(wcId)
    nativeSourcesByWc.delete(wcId)
    openPathByWc.delete(wcId)
    redactionPathByWc.delete(wcId)
    redactionFlows.delete(wcId)
    allowedByWc.delete(wcId)
    dirtyByWc.delete(wcId)
    saveAsTargetByWc.delete(wcId)
    closeSaveWaiters.cancel(wcId)
    saveAsWaiters.cancel(wcId)
  })

  wc.on('did-start-loading', () => {
    releasePdfGuiSaves(wcId)
    dirtyByWc.delete(wcId)
  })
}

export function createPdfView(openPath?: string | null): WebContentsView {
  registerPdfIpc()
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  grantAndTrack(view.webContents, openPath)
  const url = rendererUrl(runtime.rendererUrl, 'pdf')
  grantInlineCompletion(view.webContents, 'prompt', url)
  void view.webContents.loadURL(url)
  return view
}

export function startPdfStandalone(): void {
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))
  configurePdfRuntime({
    preloadPath: join(__dirname, '../preload/index.js'),
    rendererUrl: process.env.ELECTRON_RENDERER_URL,
    rendererFile: join(__dirname, '../renderer/index.html'),
    createDocument: createStandaloneDocument,
  })
  void app.whenReady().then(() => {
    installRendererProtocol({ pdf: join(__dirname, '../renderer') })
    registerPdfIpc()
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
    const argPath = process.argv.slice(1).find((a) => /\.pdf$/i.test(a) && existsSync(a))
    grantAndTrack(win.webContents, argPath)
    const url = rendererUrl(runtime.rendererUrl, 'pdf')
    grantInlineCompletion(win.webContents, 'prompt', url)
    void win.loadURL(url)
  })
  app.on('window-all-closed', () => app.quit())
}
