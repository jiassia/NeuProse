import { LegacyDocError } from './errors'

export const SPRM_LONG_TABLE = 0xd608
export const SPRM_LONG_PARAGRAPH = 0xc615

export interface Sprm {
  opcode: number
  operand: Uint8Array

  start: number
  end: number
}

function badSprm(detail: string): never {
  throw new LegacyDocError('bad_sprm', detail)
}

function isLongLengthOpcode(opcode: number): boolean {
  return opcode === SPRM_LONG_TABLE || opcode === SPRM_LONG_PARAGRAPH
}

export function sprmOperandSize(grpprl: Uint8Array, offset: number): number {
  const opcode = grpprl[offset]! | (grpprl[offset + 1]! << 8)
  const spra = (opcode >> 13) & 7
  switch (spra) {
    case 0:
    case 1:
      return 1
    case 2:
    case 4:
    case 5:
      return 2
    case 3:
      return 4
    case 7:
      return 3
    case 6: {
      const lengthBytes = isLongLengthOpcode(opcode) ? 2 : 1
      if (offset + 2 + lengthBytes > grpprl.length)
        badSprm(`sprm 0x${opcode.toString(16)} has no operand length byte`)
      if (lengthBytes === 2) {
        const declared = grpprl[offset + 2]! | (grpprl[offset + 3]! << 8)
        if (declared < 1)
          badSprm(`sprm 0x${opcode.toString(16)} declares an empty u16 operand length`)
        return declared - 1
      }
      return grpprl[offset + 2]!
    }
    default:
      return 0
  }
}

export function iterateSprms(grpprl: Uint8Array): Sprm[] {
  const read = iterateSprmsLenient(grpprl)
  if (read.truncated !== undefined) badSprm(read.truncated)
  return read.sprms
}

export function iterateSprmsLenient(grpprl: Uint8Array): { sprms: Sprm[]; truncated?: string } {
  const sprms: Sprm[] = []
  let offset = 0
  while (offset < grpprl.length) {
    if (offset + 2 > grpprl.length)
      return {
        sprms,
        truncated: `the last ${grpprl.length - offset} byte(s) of a grpprl do not hold a 2-byte sprm opcode`,
      }
    const opcode = grpprl[offset]! | (grpprl[offset + 1]! << 8)
    let size: number
    try {
      size = sprmOperandSize(grpprl, offset)
    } catch (error) {
      if (!(error instanceof LegacyDocError)) throw error
      return { sprms, truncated: error.message }
    }
    const spra = (opcode >> 13) & 7
    const headerBytes = spra === 6 ? (isLongLengthOpcode(opcode) ? 4 : 3) : 2
    if (offset + headerBytes + size > grpprl.length)
      return {
        sprms,
        truncated: `sprm 0x${opcode.toString(16)} needs ${size} operand byte(s) but the grpprl ends after ${grpprl.length - offset - headerBytes}`,
      }
    sprms.push({
      opcode,
      operand: grpprl.slice(offset + headerBytes, offset + headerBytes + size),
      start: offset,
      end: offset + headerBytes + size,
    })
    offset += headerBytes + size
  }
  return { sprms }
}

export function readSprmU8(operand: Uint8Array, offset = 0): number | undefined {
  return offset + 1 <= operand.length ? operand[offset] : undefined
}

export function readSprmU16(operand: Uint8Array, offset = 0): number | undefined {
  return offset + 2 <= operand.length ? operand[offset]! | (operand[offset + 1]! << 8) : undefined
}

export function readSprmI16(operand: Uint8Array, offset = 0): number | undefined {
  const value = readSprmU16(operand, offset)
  return value === undefined ? undefined : (value << 16) >> 16
}

export function readSprmU32(operand: Uint8Array, offset = 0): number | undefined {
  return offset + 4 <= operand.length
    ? (operand[offset]! |
        (operand[offset + 1]! << 8) |
        (operand[offset + 2]! << 16) |
        (operand[offset + 3]! << 24)) >>>
        0
    : undefined
}
