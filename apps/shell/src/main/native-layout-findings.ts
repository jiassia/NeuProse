import { matchesElementRef, type SlideElement } from '@neuprose/pptx-engine'

const EMU_PER_PT = 12_700

export function withSceneElementRefs<
  F extends {
    el?: string
    els?: readonly string[]
    suggest?: { box?: { x: number; y: number; cx: number; cy: number }; guidance?: string }
  },
>(
  findings: readonly F[],
  slideId: string,
  slide: { elements: readonly SlideElement[] } | undefined,
  objectMap: readonly { slideId: string; semanticId: string; nativeId: string }[],
): (F & {
  sceneElementId?: string
  sceneElementRefs?: { nativeId: string; sceneElementId?: string }[]
  sceneSuggest?:
    | { elementId: string; box: { x: number; y: number; width: number; height: number } }
    | { elementId: string; guidance: string }
})[] {
  if (!slide) return [...findings]
  const semanticId = (id: string) => {
    const native = slide.elements.find((element) => matchesElementRef(element, id))
    return native &&
      objectMap.find((map) => map.slideId === slideId && matchesElementRef(native, map.nativeId))
        ?.semanticId
  }
  return findings.map((finding) => {
    const id = finding.el ? semanticId(finding.el) : undefined
    const box = finding.suggest?.box
    const pt = (emu: number) => Math.round((emu / EMU_PER_PT) * 10) / 10
    const refs = finding.els?.map((nativeId) => {
      const sceneElementId = semanticId(nativeId)
      return { nativeId, ...(sceneElementId ? { sceneElementId } : {}) }
    })
    return {
      ...finding,
      ...(id ? { sceneElementId: id } : {}),
      ...(refs ? { sceneElementRefs: refs } : {}),
      ...(id && box
        ? {
            sceneSuggest: {
              elementId: id,
              box: { x: pt(box.x), y: pt(box.y), width: pt(box.cx), height: pt(box.cy) },
            },
          }
        : id && finding.suggest?.guidance
          ? { sceneSuggest: { elementId: id, guidance: finding.suggest.guidance } }
          : {}),
    }
  })
}
