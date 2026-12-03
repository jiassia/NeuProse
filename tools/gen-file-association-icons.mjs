import { execFileSync } from 'node:child_process'
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { chromium } from 'playwright'

const root = join(dirname(fileURLToPath(import.meta.url)), '..')
const svgDir = join(root, 'apps/shell/src/renderer/src/assets')
const outDir = join(root, 'apps/shell/build')

const TYPES = {
  docx: 'file-docx.svg',
  xlsx: 'file-xlsx.svg',
  pptx: 'file-pptx.svg',
  pdf: 'file-pdf.svg',
  md: 'file-md.svg',
  txt: 'file-txt.svg',
  json: 'file-json.svg',
}

const MAC_CONTENT_RATIO = 824 / 1024

const MAC_CANVAS_SIZES = [16, 32, 64, 128, 256, 512, 1024]
const ICONSET_ENTRIES = [
  ['icon_16x16.png', 16],
  ['icon_16x16@2x.png', 32],
  ['icon_32x32.png', 32],
  ['icon_32x32@2x.png', 64],
  ['icon_128x128.png', 128],
  ['icon_128x128@2x.png', 256],
  ['icon_256x256.png', 256],
  ['icon_256x256@2x.png', 512],
  ['icon_512x512.png', 512],
  ['icon_512x512@2x.png', 1024],
]
const WIN_SIZES = [16, 24, 32, 48, 64, 128, 256]

function buildIco(entries) {
  const header = Buffer.alloc(6)
  header.writeUInt16LE(0, 0)
  header.writeUInt16LE(1, 2)
  header.writeUInt16LE(entries.length, 4)
  const dir = Buffer.alloc(16 * entries.length)
  let offset = header.length + dir.length
  entries.forEach(({ size, png }, i) => {
    const o = i * 16
    dir.writeUInt8(size >= 256 ? 0 : size, o)
    dir.writeUInt8(size >= 256 ? 0 : size, o + 1)
    dir.writeUInt8(0, o + 2)
    dir.writeUInt8(0, o + 3)
    dir.writeUInt16LE(1, o + 4)
    dir.writeUInt16LE(32, o + 6)
    dir.writeUInt32LE(png.length, o + 8)
    dir.writeUInt32LE(offset, o + 12)
    offset += png.length
  })
  return Buffer.concat([header, dir, ...entries.map((e) => e.png)])
}

async function renderPng(browser, svgDataUrl, canvasSize, contentSize) {
  const page = await browser.newPage({
    deviceScaleFactor: 1,
    viewport: { width: canvasSize, height: canvasSize },
  })
  await page.setContent(
    `<body style="margin:0"><div style="width:${canvasSize}px;height:${canvasSize}px;display:flex;align-items:center;justify-content:center">` +
      `<img src="${svgDataUrl}" style="width:${contentSize}px;height:${contentSize}px"></div></body>`,
  )
  try {
    return await page.screenshot({ omitBackground: true })
  } finally {
    await page.close()
  }
}

const browser = await chromium.launch({ channel: 'chrome', headless: true })
const tmp = mkdtempSync(join(tmpdir(), 'neuprose-file-icons-'))

try {
  for (const [type, svgName] of Object.entries(TYPES)) {
    const svg = readFileSync(join(svgDir, svgName))
    const dataUrl = `data:image/svg+xml;base64,${svg.toString('base64')}`

    const macPngs = new Map()
    for (const size of MAC_CANVAS_SIZES) {
      macPngs.set(
        size,
        await renderPng(browser, dataUrl, size, Math.round(size * MAC_CONTENT_RATIO)),
      )
    }
    const iconset = join(tmp, `${type}.iconset`)
    mkdirSync(iconset, { recursive: true })
    for (const [name, size] of ICONSET_ENTRIES) {
      writeFileSync(join(iconset, name), macPngs.get(size))
    }
    execFileSync('iconutil', ['-c', 'icns', iconset, '-o', join(outDir, `${type}.icns`)])

    const winEntries = []
    for (const size of WIN_SIZES) {
      winEntries.push({ size, png: await renderPng(browser, dataUrl, size, size) })
    }
    writeFileSync(join(outDir, `${type}.ico`), buildIco(winEntries))

    console.log(`generated ${type}.icns + ${type}.ico`)
  }
} finally {
  rmSync(tmp, { recursive: true, force: true })
  await browser.close()
}
