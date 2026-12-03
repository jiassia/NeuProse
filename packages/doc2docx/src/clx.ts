import { LegacyDocError } from './errors'

export interface Piece {

  cpStart: number

  cpEnd: number

  fc: number

  compressed: boolean
}

export interface PieceTable {

  cps: number[]
  pieces: Piece[]
}

export interface ParseClxOptions {

  ccpText: number

  wordDocumentLength: number
}

const CLX_PRC = 0x01
const CLX_PCDT = 0x02

const PCD_BYTES = 8
const CP_BYTES = 4

const FC_COMPRESSED = 0x40000000

const FC_OFFSET_MASK = 0x3fffffff
const FC_RESERVED = 0x80000000

function badClx(detail: string): never {
  throw new LegacyDocError('bad_clx', detail)
}

function badPieceTable(detail: string): never {
  throw new LegacyDocError('bad_piece_table', detail)
}

export function parseClx(
  table: Uint8Array,
  fcClx: number,
  lcbClx: number,
  options: ParseClxOptions,
): PieceTable {
  if (lcbClx < CP_BYTES + 1) badClx(`the CLX length ${lcbClx} is too small for a Pcdt record`)
  if (fcClx > table.length || lcbClx > table.length - fcClx)
    badClx(`the CLX range (${fcClx}+${lcbClx}) lies outside the ${table.length}-byte table stream`)
  const view = new DataView(table.buffer, table.byteOffset, table.byteLength)
  const end = fcClx + lcbClx

  let offset = fcClx
  let plcStart = -1
  let plcLength = 0
  while (offset < end) {
    const kind = table[offset]!
    if (kind === CLX_PRC) {
      if (offset + 3 > end) badClx('a Prc record header ends outside the CLX')
      const cb = view.getUint16(offset + 1, true)
      if (offset + 3 + cb > end) badClx(`a Prc record of ${cb} bytes ends outside the CLX`)
      offset += 3 + cb
      continue
    }
    if (kind === CLX_PCDT) {
      if (offset + 5 > end) badClx('the Pcdt record header ends outside the CLX')
      const lcb = view.getUint32(offset + 1, true)
      if (lcb > end - offset - 5) badClx(`the Pcdt payload of ${lcb} bytes ends outside the CLX`)
      plcStart = offset + 5
      plcLength = lcb
      break
    }
    badClx(`unknown CLX record type 0x${kind.toString(16)} at offset ${offset - fcClx}`)
  }
  if (plcStart < 0) badClx('the CLX has no Pcdt piece-table record')
  if (plcLength < CP_BYTES)
    badClx(`the PlcPcd payload is ${plcLength} bytes, too short for a single CP`)
  if ((plcLength - CP_BYTES) % (CP_BYTES + PCD_BYTES) !== 0)
    badClx(`the PlcPcd payload length ${plcLength} is not 12n+4`)

  const pieceCount = (plcLength - CP_BYTES) / (CP_BYTES + PCD_BYTES)
  if (pieceCount === 0) {
    if (options.ccpText > 0)
      badPieceTable(`the piece table is empty but ccpText is ${options.ccpText}`)
    return { cps: [], pieces: [] }
  }

  const cps: number[] = []
  for (let index = 0; index <= pieceCount; index++)
    cps.push(view.getUint32(plcStart + index * CP_BYTES, true))
  if (cps[0] !== 0) badPieceTable(`the first CP is ${cps[0]}, not 0`)
  for (let index = 1; index <= pieceCount; index++) {
    if (cps[index]! <= cps[index - 1]!)
      badPieceTable(
        `piece boundaries are not strictly increasing (${cps[index - 1]} -> ${cps[index]})`,
      )
  }

  if (cps[pieceCount]! < options.ccpText)
    badPieceTable(
      `the piece table ends at CP ${cps[pieceCount]}, before the ${options.ccpText}-character body text`,
    )

  const pieces: Piece[] = []
  const pcdsStart = plcStart + (pieceCount + 1) * CP_BYTES
  for (let index = 0; index < pieceCount; index++) {
    const pcdStart = pcdsStart + index * PCD_BYTES

    const fcRaw = view.getUint32(pcdStart + 2, true)
    const chars = cps[index + 1]! - cps[index]!
    if ((fcRaw & FC_RESERVED) !== 0) badPieceTable(`piece ${index}: the reserved fc bit 31 is set`)
    const compressed = (fcRaw & FC_COMPRESSED) !== 0
    const masked = fcRaw & FC_OFFSET_MASK
    if (compressed && (masked & 1) !== 0)
      badPieceTable(`piece ${index}: a compressed piece has an odd byte offset`)
    const fc = compressed ? masked / 2 : masked
    const byteLength = compressed ? chars : chars * 2
    if (fc > options.wordDocumentLength || byteLength > options.wordDocumentLength - fc)
      badPieceTable(
        `piece ${index} text range (${fc}+${byteLength}) lies outside the ${options.wordDocumentLength}-byte WordDocument stream`,
      )
    pieces.push({
      cpStart: cps[index]!,
      cpEnd: cps[index + 1]!,
      fc,
      compressed,
    })
  }
  return { cps, pieces }
}
