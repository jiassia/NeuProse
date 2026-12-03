const COPTS60_OFFSET = 0x08
const COPTS_OFFSET = 0x1fc
const COPTS_LENGTH = 32

const WORD97_COPTS = [0x00, 0xf0, 0x10, 0x00, 0xdf, 0xdf, 0x03, 0x02]

const COPTS_FLAGS: Array<[string, number, number, boolean?]> = [
  ['useSingleBorderforContiguousCells', 1, 0],
  ['wpJustification', 3, 6],
  ['noTabHangInd', 0, 0],
  ['noLeading', 2, 3],
  ['spaceForUL', 2, 4, true],
  ['noColumnBalance', 0, 5],
  ['balanceSingleByteDoubleByteWidth', 1, 7, true],
  ['noExtraLineSpacing', 3, 3],
  ['doNotLeaveBackslashAlone', 1, 4, true],
  ['ulTrailSpace', 1, 6, true],
  ['doNotExpandShiftReturn', 1, 5, true],
  ['lineWrapLikeWord6', 3, 1],
  ['printBodyTextBeforeHeader', 2, 2],
  ['printColBlack', 0, 4],
  ['wpSpaceWidth', 3, 5],
  ['showBreaksInFrames', 1, 2],
  ['subFontBySize', 3, 0],
  ['suppressTopSpacing', 0, 7],
  ['suppressTopSpacingWP', 2, 0],
  ['suppressSpBfAfterPgBrk', 0, 2],
  ['swapBordersFacingPages', 1, 3],
  ['convMailMergeEsc', 0, 6],
  ['truncateFontHeightsLikeWP6', 2, 7],
  ['mwSmallCaps', 2, 5],
  ['usePrinterMetrics', 3, 7],
  ['doNotSuppressParagraphBorders', 3, 2],
  ['wrapTrailSpaces', 0, 3],
  ['footnoteLayoutLikeWW8', 4, 1],
  ['shapeLayoutLikeWW8', 4, 0],
  ['alignTablesRowByRow', 4, 6],
  ['forgetLastTabAlignment', 4, 4],
  ['adjustLineHeightInTable', 4, 3, true],
  ['autoSpaceLikeWord95', 4, 5],
  ['noSpaceRaiseLower', 0, 1],
  ['doNotUseHTMLParagraphAutoSpacing', 4, 2],
  ['layoutRawTableWidth', 4, 7],
  ['layoutTableRowsApart', 5, 0],
  ['useWord97LineBreakRules', 5, 1],
  ['doNotBreakWrappedTables', 5, 2],
  ['doNotSnapToGridInCell', 5, 3],
  ['selectFldWithFirstOrLastChar', 5, 4],
  ['applyBreakingRules', 5, 5],
  ['doNotWrapTextWithPunct', 5, 6],
  ['doNotUseEastAsianBreakRules', 5, 7],
  ['useWord2002TableStyleRules', 6, 0],
  ['growAutofit', 6, 1],
]

const UNDERLINE_TAB_IN_NUM_LIST: [number, number] = [7, 1]

export function compatOptionsOf(dop: Uint8Array | undefined): string[] {
  const copts = coptsOf(dop)
  const out: string[] = []
  for (const [name, byte, bit, whenClear] of COPTS_FLAGS) {
    const set = (copts[byte]! & (1 << bit)) !== 0
    if (set !== Boolean(whenClear)) out.push(name)
  }
  if (copts[UNDERLINE_TAB_IN_NUM_LIST[0]]! & (1 << UNDERLINE_TAB_IN_NUM_LIST[1]))
    out.push('underlineTabInNumList')
  return out
}

function coptsOf(dop: Uint8Array | undefined): Uint8Array {
  const copts = new Uint8Array(COPTS_LENGTH)
  copts.set(WORD97_COPTS)

  if (!dop || dop.length < COPTS_OFFSET + COPTS_LENGTH) return copts
  if (
    dop[COPTS_OFFSET] !== dop[COPTS60_OFFSET] ||
    dop[COPTS_OFFSET + 1] !== dop[COPTS60_OFFSET + 1]
  )
    return copts
  copts.set(dop.subarray(COPTS_OFFSET, COPTS_OFFSET + COPTS_LENGTH))
  return copts
}
