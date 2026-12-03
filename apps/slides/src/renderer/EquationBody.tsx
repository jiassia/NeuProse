import { useEffect, useState } from 'react'
import { Image as KonvaImage } from 'react-konva'
import type { ShapeRenderNode } from '@neuprose/pptx-render'
import { equationImageKey, loadEquationImage, peekEquationImage } from './equation-render'

export function EquationBody({ node }: { node: ShapeRenderNode }) {
  const key = equationImageKey(node)
  const [image, setImage] = useState(() => peekEquationImage(node))
  useEffect(() => {
    let active = true
    setImage(peekEquationImage(node))
    void loadEquationImage(node)
      .then((value) => {
        if (active) setImage(value)
      })
      .catch((error) => console.error('Equation typesetting failed', error))
    return () => {
      active = false
    }
  }, [key])
  return image ? (
    <KonvaImage image={image} width={node.box.w} height={node.box.h} listening={false} />
  ) : null
}
