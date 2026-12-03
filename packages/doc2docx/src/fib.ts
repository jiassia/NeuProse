import { LegacyDocError } from './errors'

export const FIB_IDENT = 0xa5ec

export const MIN_SUPPORTED_NFIB = 0x00c1

export const MAX_SUPPORTED_NFIB = 0x0112

const FIB_BASE_BYTES = 32

const FLAG_ENCRYPTED = 0x0100
const FLAG_WHICH_TABLE_STREAM = 0x0200
const FLAG_FAR_EAST = 0x4000
const FLAG_OBFUSCATED = 0x8000

export interface FibPair {
  fc: number
  lcb: number
}

export interface FibInfo {

  nFib: number

  flags: number
  encrypted: boolean
  obfuscated: boolean

  farEast: boolean

  tableStream: '0Table' | '1Table'

  ccpText: number
  ccpFtn: number
  ccpHdd: number
  ccpAtn: number
  ccpEdn: number
  ccpTxbx: number
  ccpHdrTxbx: number

  fcClx: number
  lcbClx: number

  fcStshf: number
  lcbStshf: number

  fcPlcfsed: number
  lcbPlcfsed: number

  fcPlcfhdd: number
  lcbPlcfhdd: number

  fcPlcffndRef: number
  lcbPlcffndRef: number
  fcPlcffndTxt: number
  lcbPlcffndTxt: number

  fcPlcfendRef: number
  lcbPlcfendRef: number
  fcPlcfendTxt: number
  lcbPlcfendTxt: number

  fcPlfLst: number
  lcbPlfLst: number

  fcPlfLfo: number
  lcbPlfLfo: number

  fcSttbfFfn: number
  lcbSttbfFfn: number

  fcPlcfbteChpx: number
  lcbPlcfbteChpx: number
  fcPlcfbtePapx: number
  lcbPlcfbtePapx: number

  fcDop: number
  lcbDop: number

  fcPlcSpaMom: number
  lcbPlcSpaMom: number
  fcPlcSpaHdr: number
  lcbPlcSpaHdr: number

  fcDggInfo: number
  lcbDggInfo: number

  fcPlcfandRef: number
  lcbPlcfandRef: number
  fcPlcfandTxt: number
  lcbPlcfandTxt: number
  fcSttbfAtnBkmk: number
  lcbSttbfAtnBkmk: number
  fcPlcfAtnBkf: number
  lcbPlcfAtnBkf: number
  fcPlcfAtnBkl: number
  lcbPlcfAtnBkl: number
  fcSttbfRMark: number
  lcbSttbfRMark: number
  fcAtrdExtra: number
  lcbAtrdExtra: number

  fcPlcftxbxTxt: number
  lcbPlcftxbxTxt: number
  fcPlcfHdrtxbxTxt: number
  lcbPlcfHdrtxbxTxt: number
}

const LW_CCP_TEXT = 3
const LW_CCP_FTN = 4
const LW_CCP_HDD = 5
const LW_CCP_ATN = 7
const LW_CCP_EDN = 8
const LW_CCP_TXBX = 9
const LW_CCP_HDR_TXBX = 10

const PAIR_STSHF = 1
const PAIR_PLCFFND_REF = 2
const PAIR_PLCFFND_TXT = 3
const PAIR_PLCFAND_REF = 4
const PAIR_PLCFAND_TXT = 5
const PAIR_PLCFSED = 6
const PAIR_PLCFHDD = 11
const PAIR_PLCFBTE_CHPX = 12
const PAIR_STTBF_FFN = 15
const PAIR_PLFLST = 73
const PAIR_PLFLFO = 74
const PAIR_PLCFBTE_PAPX = 13
const PAIR_DOP = 31
const PAIR_CLX = 33
const PAIR_PLC_SPA_MOM = 40
const PAIR_PLC_SPA_HDR = 41
const PAIR_PLCFEND_REF = 46
const PAIR_PLCFEND_TXT = 47
const PAIR_STTBF_ATN_BKMK = 37
const PAIR_PLCF_ATN_BKF = 42
const PAIR_PLCF_ATN_BKL = 43
const PAIR_DGG_INFO = 50
const PAIR_STTBF_RMARK = 51

const PAIR_ATRD_EXTRA = 112
const PAIR_PLCF_TXBX_TXT = 56
const PAIR_PLCF_HDR_TXBX_TXT = 58

const MIN_PAIR_COUNT = 34

function badFib(detail: string): never {
  throw new LegacyDocError('bad_fib', detail)
}

class FibReader {
  readonly view: DataView

  constructor(private readonly bytes: Uint8Array) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  }

  get length(): number {
    return this.bytes.length
  }

  need(offset: number, size: number, what: string): void {
    if (offset < 0 || size < 0 || offset + size > this.bytes.length)
      badFib(`the header ends before ${what} (needs bytes ${offset}-${offset + size})`)
  }

  u16(offset: number, what: string): number {
    this.need(offset, 2, what)
    return this.view.getUint16(offset, true)
  }

  u32(offset: number, what: string): number {
    this.need(offset, 4, what)
    return this.view.getUint32(offset, true)
  }
}

function fibPair(reader: FibReader, pairsStart: number, pairCount: number, index: number): FibPair {
  if (index >= pairCount)
    badFib(`the header has ${pairCount} fc/lcb pairs, so pair ${index} is missing`)
  const offset = pairsStart + index * 8
  return {
    fc: reader.u32(offset, `fc/lcb pair ${index}`),
    lcb: reader.u32(offset + 4, `fc/lcb pair ${index}`),
  }
}

function validatePairRange(pair: FibPair, streamLength: number, what: string): void {
  if (pair.lcb === 0) return
  if (pair.fc > streamLength || pair.lcb > streamLength - pair.fc)
    badFib(
      `the ${what} range (${pair.fc}+${pair.lcb}) lies outside the ${streamLength}-byte table stream`,
    )
}

export function parseFib(wordDocument: Uint8Array): FibInfo {
  const reader = new FibReader(wordDocument)
  if (wordDocument.length < FIB_BASE_BYTES)
    badFib(
      `the WordDocument stream is only ${wordDocument.length} bytes, shorter than the 32-byte FibBase`,
    )

  const wIdent = reader.u16(0, 'FibBase.wIdent')
  if (wIdent !== FIB_IDENT)
    badFib(`FibBase.wIdent is 0x${wIdent.toString(16)}, expected 0x${FIB_IDENT.toString(16)}`)
  const nFib = reader.u16(2, 'FibBase.nFib')
  if (nFib < MIN_SUPPORTED_NFIB)
    throw new LegacyDocError(
      'unsupported_version',
      `nFib 0x${nFib.toString(16)} is a Word 6/95 or older document; Word 97-2003 is the oldest supported format`,
    )
  if (nFib > MAX_SUPPORTED_NFIB)
    throw new LegacyDocError(
      'unsupported_version',
      `nFib 0x${nFib.toString(16)} is newer than Word 2003`,
    )
  const flags = reader.u16(10, 'FibBase.flags')
  const encrypted = (flags & FLAG_ENCRYPTED) !== 0
  const obfuscated = (flags & FLAG_OBFUSCATED) !== 0
  if (encrypted) throw new LegacyDocError('encrypted', 'FibBase.fEncrypted is set')
  const tableStream = (flags & FLAG_WHICH_TABLE_STREAM) !== 0 ? '1Table' : '0Table'

  let offset = FIB_BASE_BYTES
  const csw = reader.u16(offset, 'csw')
  offset += 2
  reader.need(offset, csw * 2, 'FibRgW97')
  offset += csw * 2

  const cslw = reader.u16(offset, 'cslw')
  offset += 2
  if (cslw < LW_CCP_TEXT + 1) badFib(`FibRgLw97 has ${cslw} dwords, too few to carry ccpText`)
  reader.need(offset, cslw * 4, 'FibRgLw97')
  const lwStart = offset
  const lw = (index: number): number =>
    index < cslw ? reader.view.getUint32(lwStart + index * 4, true) : 0
  const ccpText = lw(LW_CCP_TEXT)
  const ccpFtn = lw(LW_CCP_FTN)
  const ccpHdd = lw(LW_CCP_HDD)
  const ccpAtn = lw(LW_CCP_ATN)
  const ccpEdn = lw(LW_CCP_EDN)
  const ccpTxbx = lw(LW_CCP_TXBX)
  const ccpHdrTxbx = lw(LW_CCP_HDR_TXBX)
  offset += cslw * 4

  const pairCount = reader.u16(offset, 'cbRgFcLcb')
  offset += 2
  if (pairCount < MIN_PAIR_COUNT)
    badFib(
      `the header has ${pairCount} fc/lcb pairs, fewer than the ${MIN_PAIR_COUNT} Word 97 needs`,
    )
  reader.need(offset, pairCount * 8, 'FibRgFcLcb97')
  const pairsStart = offset

  const stshf = fibPair(reader, pairsStart, pairCount, PAIR_STSHF)
  const plcfsed = fibPair(reader, pairsStart, pairCount, PAIR_PLCFSED)
  const plcfhdd = fibPair(reader, pairsStart, pairCount, PAIR_PLCFHDD)
  const plcffndRef = fibPair(reader, pairsStart, pairCount, PAIR_PLCFFND_REF)
  const plcffndTxt = fibPair(reader, pairsStart, pairCount, PAIR_PLCFFND_TXT)

  const optionalPair = (index: number): FibPair =>
    index < pairCount ? fibPair(reader, pairsStart, pairCount, index) : { fc: 0, lcb: 0 }
  const plflst = optionalPair(PAIR_PLFLST)
  const plflfo = optionalPair(PAIR_PLFLFO)
  const plcSpaMom = optionalPair(PAIR_PLC_SPA_MOM)
  const plcSpaHdr = optionalPair(PAIR_PLC_SPA_HDR)
  const dggInfo = optionalPair(PAIR_DGG_INFO)
  const plcfendRef = optionalPair(PAIR_PLCFEND_REF)
  const plcfendTxt = optionalPair(PAIR_PLCFEND_TXT)
  const plcfandRef = fibPair(reader, pairsStart, pairCount, PAIR_PLCFAND_REF)
  const plcfandTxt = fibPair(reader, pairsStart, pairCount, PAIR_PLCFAND_TXT)
  const sttbfAtnBkmk = optionalPair(PAIR_STTBF_ATN_BKMK)
  const plcfAtnBkf = optionalPair(PAIR_PLCF_ATN_BKF)
  const plcfAtnBkl = optionalPair(PAIR_PLCF_ATN_BKL)
  const sttbfRMark = optionalPair(PAIR_STTBF_RMARK)
  const atrdExtra = optionalPair(PAIR_ATRD_EXTRA)
  const txbxTxt = optionalPair(PAIR_PLCF_TXBX_TXT)
  const hdrTxbxTxt = optionalPair(PAIR_PLCF_HDR_TXBX_TXT)
  const sttbfFfn = fibPair(reader, pairsStart, pairCount, PAIR_STTBF_FFN)
  const chpx = fibPair(reader, pairsStart, pairCount, PAIR_PLCFBTE_CHPX)
  const papx = fibPair(reader, pairsStart, pairCount, PAIR_PLCFBTE_PAPX)
  const dop = fibPair(reader, pairsStart, pairCount, PAIR_DOP)
  const clx = fibPair(reader, pairsStart, pairCount, PAIR_CLX)
  if (clx.lcb === 0) badFib('the header carries no CLX piece table (fcClx/lcbClx are empty)')

  return {
    nFib,
    flags,
    encrypted,
    obfuscated,
    farEast: (flags & FLAG_FAR_EAST) !== 0,
    tableStream,
    ccpText,
    ccpFtn,
    ccpHdd,
    ccpAtn,
    ccpEdn,
    ccpTxbx,
    ccpHdrTxbx,
    fcClx: clx.fc,
    lcbClx: clx.lcb,
    fcStshf: stshf.fc,
    lcbStshf: stshf.lcb,
    fcPlcfsed: plcfsed.fc,
    lcbPlcfsed: plcfsed.lcb,
    fcPlcfhdd: plcfhdd.fc,
    lcbPlcfhdd: plcfhdd.lcb,
    fcPlcffndRef: plcffndRef.fc,
    lcbPlcffndRef: plcffndRef.lcb,
    fcPlcffndTxt: plcffndTxt.fc,
    lcbPlcffndTxt: plcffndTxt.lcb,
    fcPlcfendRef: plcfendRef.fc,
    lcbPlcfendRef: plcfendRef.lcb,
    fcPlcfendTxt: plcfendTxt.fc,
    lcbPlcfendTxt: plcfendTxt.lcb,
    fcPlfLst: plflst.fc,
    lcbPlfLst: plflst.lcb,
    fcPlfLfo: plflfo.fc,
    lcbPlfLfo: plflfo.lcb,
    fcSttbfFfn: sttbfFfn.fc,
    lcbSttbfFfn: sttbfFfn.lcb,
    fcPlcfbteChpx: chpx.fc,
    lcbPlcfbteChpx: chpx.lcb,
    fcPlcfbtePapx: papx.fc,
    lcbPlcfbtePapx: papx.lcb,
    fcDop: dop.fc,
    lcbDop: dop.lcb,
    fcPlcSpaMom: plcSpaMom.fc,
    lcbPlcSpaMom: plcSpaMom.lcb,
    fcPlcSpaHdr: plcSpaHdr.fc,
    lcbPlcSpaHdr: plcSpaHdr.lcb,
    fcDggInfo: dggInfo.fc,
    lcbDggInfo: dggInfo.lcb,
    fcPlcfandRef: plcfandRef.fc,
    lcbPlcfandRef: plcfandRef.lcb,
    fcPlcfandTxt: plcfandTxt.fc,
    lcbPlcfandTxt: plcfandTxt.lcb,
    fcSttbfAtnBkmk: sttbfAtnBkmk.fc,
    lcbSttbfAtnBkmk: sttbfAtnBkmk.lcb,
    fcPlcfAtnBkf: plcfAtnBkf.fc,
    lcbPlcfAtnBkf: plcfAtnBkf.lcb,
    fcPlcfAtnBkl: plcfAtnBkl.fc,
    lcbPlcfAtnBkl: plcfAtnBkl.lcb,
    fcSttbfRMark: sttbfRMark.fc,
    lcbSttbfRMark: sttbfRMark.lcb,
    fcAtrdExtra: atrdExtra.fc,
    lcbAtrdExtra: atrdExtra.lcb,
    fcPlcftxbxTxt: txbxTxt.fc,
    lcbPlcftxbxTxt: txbxTxt.lcb,
    fcPlcfHdrtxbxTxt: hdrTxbxTxt.fc,
    lcbPlcfHdrtxbxTxt: hdrTxbxTxt.lcb,
  }
}

export function validateFibTableRanges(fib: FibInfo, tableLength: number): void {
  validatePairRange({ fc: fib.fcStshf, lcb: fib.lcbStshf }, tableLength, 'stylesheet (fcStshf)')
  validatePairRange(
    { fc: fib.fcPlcfsed, lcb: fib.lcbPlcfsed },
    tableLength,
    'section table (fcPlcfsed)',
  )
  validatePairRange(
    { fc: fib.fcPlcfhdd, lcb: fib.lcbPlcfhdd },
    tableLength,
    'header/footer table (fcPlcfhdd)',
  )
  for (const [fc, lcb, what] of [
    [fib.fcPlcffndRef, fib.lcbPlcffndRef, 'footnote reference table (fcPlcffndRef)'],
    [fib.fcPlcffndTxt, fib.lcbPlcffndTxt, 'footnote text table (fcPlcffndTxt)'],
    [fib.fcPlcfendRef, fib.lcbPlcfendRef, 'endnote reference table (fcPlcfendRef)'],
    [fib.fcPlcfendTxt, fib.lcbPlcfendTxt, 'endnote text table (fcPlcfendTxt)'],
  ] as const)
    validatePairRange({ fc, lcb }, tableLength, what)
  validatePairRange({ fc: fib.fcPlfLst, lcb: fib.lcbPlfLst }, tableLength, 'list table (fcPlfLst)')
  validatePairRange(
    { fc: fib.fcPlfLfo, lcb: fib.lcbPlfLfo },
    tableLength,
    'list override table (fcPlfLfo)',
  )
  validatePairRange(
    { fc: fib.fcSttbfFfn, lcb: fib.lcbSttbfFfn },
    tableLength,
    'font table (fcSttbfFfn)',
  )
  validatePairRange(
    { fc: fib.fcPlcfbteChpx, lcb: fib.lcbPlcfbteChpx },
    tableLength,
    'CHPX bin table (fcPlcfbteChpx)',
  )
  validatePairRange(
    { fc: fib.fcPlcfbtePapx, lcb: fib.lcbPlcfbtePapx },
    tableLength,
    'PAPX bin table (fcPlcfbtePapx)',
  )
  validatePairRange({ fc: fib.fcDop, lcb: fib.lcbDop }, tableLength, 'document properties (fcDop)')
}
