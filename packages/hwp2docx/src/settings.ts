import type JSZip from 'jszip'
import { addDocumentPart } from './parts'

const SETTINGS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings'
const SETTINGS_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'

const COMPAT = '<w:compat><w:balanceSingleByteDoubleByteWidth/><w:useFELayout/></w:compat>'

const KOREAN = '<w:lang w:val="ko-KR" w:eastAsia="ko-KR"/>'

async function withKoreanDefaults(zip: JSZip): Promise<void> {
  const styles = await zip.file('word/styles.xml')?.async('string')
  if (!styles || /<w:rPrDefault>.*?<w:lang\b.*?<\/w:rPrDefault>/s.test(styles)) return
  const next = styles.replace(
    /(<w:rPrDefault><w:rPr>.*?)(<\/w:rPr><\/w:rPrDefault>)/s,
    `$1${KOREAN}$2`,
  )
  if (next !== styles) zip.file('word/styles.xml', next)
}

export async function addHangulLayoutSettings(zip: JSZip): Promise<void> {
  if (zip.file('word/settings.xml')) return
  await withKoreanDefaults(zip)
  await addDocumentPart(
    zip,
    'settings.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${COMPAT}</w:settings>`,
    SETTINGS_REL,
    SETTINGS_CT,
  )
}
