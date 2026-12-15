import { createHash } from 'node:crypto'
import { writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import type { AgentImage, AgentMessage } from '@neuprose/agent-core'

const maxImages = 16
const maxImageBytes = 12 * 1024 * 1024
const maxTurnBytes = 24 * 1024 * 1024
const extensions = new Map([
  ['image/png', '.png'],
  ['image/jpeg', '.jpg'],
  ['image/jpg', '.jpg'],
  ['image/gif', '.gif'],
  ['image/webp', '.webp'],
])
const pngHeader = Buffer.from('89504e470d0a1a0a', 'hex')

function matchesImageHeader(bytes: Buffer, extension: string): boolean {
  if (extension === '.png')
    return (
      bytes.length >= 33 &&
      bytes.subarray(0, 8).equals(pngHeader) &&
      bytes.readUInt32BE(8) === 13 &&
      bytes.toString('latin1', 12, 16) === 'IHDR'
    )
  if (extension === '.jpg')
    return bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff
  if (extension === '.gif')
    return bytes.length >= 13 && ['GIF87a', 'GIF89a'].includes(bytes.toString('latin1', 0, 6))
  return (
    bytes.length >= 16 &&
    bytes.toString('latin1', 0, 4) === 'RIFF' &&
    bytes.toString('latin1', 8, 12) === 'WEBP' &&
    ['VP8 ', 'VP8L', 'VP8X'].includes(bytes.toString('latin1', 12, 16))
  )
}

export function codexMessageFingerprint(message: AgentMessage): string {
  // 使用带有图片内容及归属的原消息，而非仅带 image-N 标签的提示投影。
  return createHash('sha256').update(JSON.stringify(message)).digest('hex')
}

// Incremental delivery is safe only for a complete, matching tool batch.
// Replays, edits to the transcript and additional user input need a new thread.
export function matchesEditorReply(tail: AgentMessage[], expected?: string): boolean {
  const [reply, results] = tail
  if (tail.length !== 2 || reply?.role !== 'assistant' || results?.role !== 'tool' ||
      !expected || codexMessageFingerprint(reply) !== expected || !reply.toolCalls?.length) return false
  const pending = new Map(reply.toolCalls.map(call => [call.id, call.name]))
  return results.results.every(result => pending.get(result.id) === result.name && pending.delete(result.id)) &&
    pending.size === 0
}

export function conversationForPrompt(messages: AgentMessage[]) {
  const files: { name: string; bytes: Buffer }[] = []
  let total = 0
  const attach = (images?: AgentImage[]) => {
    if (images === undefined) return {}
    if (!Array.isArray(images) || images.length > maxImages - files.length)
      throw new Error('Invalid Codex image attachment count')
    const names: string[] = []
    for (const image of images) {
      const extension =
        typeof image?.mime === 'string' ? extensions.get(image.mime.toLowerCase()) : undefined
      const data = image?.base64
      if (
        !extension ||
        typeof data !== 'string' ||
        !data.length ||
        data.length % 4 !== 0 ||
        data.length > 4 * Math.ceil(Math.min(maxImageBytes, maxTurnBytes - total) / 3) ||
        !/^[a-zA-Z0-9+/]+={0,2}$/.test(data)
      )
        throw new Error('Invalid or oversized inline Codex image attachment')
      const bytes = Buffer.from(data, 'base64')
      if (
        bytes.length > maxImageBytes ||
        bytes.length > maxTurnBytes - total ||
        bytes.toString('base64') !== data ||
        !matchesImageHeader(bytes, extension)
      )
        throw new Error('Invalid or oversized inline Codex image attachment')
      total += bytes.length
      const name = `image-${files.length + 1}`
      names.push(name)
      files.push({ name: name + extension, bytes })
    }
    return names.length ? { attachedImages: names } : {}
  }
  const conversation = messages.map((message) => {
    if (message.role === 'user')
      return { role: message.role, text: message.text, ...attach(message.images) }
    if (message.role === 'assistant')
      return {
        role: message.role,
        text: message.text,
        ...(message.toolCalls?.length
          ? { toolCalls: message.toolCalls.map(({ id, name, input }) => ({ id, name, input })) }
          : {}),
      }
    return {
      role: message.role,
      results: message.results.map(({ id, name, output, isError, images }) => ({
        id,
        name,
        output,
        ...(isError !== undefined ? { isError } : {}),
        ...attach(images),
      })),
    }
  })
  return { conversation, files }
}

export async function materializeImages(
  prepared: ReturnType<typeof conversationForPrompt>,
  tempDir: string,
): Promise<string[]> {
  const paths: string[] = []
  for (const file of prepared.files) {
    const match = /^image-([1-9]\d*)\.(png|jpg|gif|webp)$/.exec(file.name)
    if (!match || match[0] !== file.name || Number(match[1]) !== paths.length + 1)
      throw new Error('Invalid Codex attachment filename')
    const path = join(tempDir, file.name)
    await writeFile(path, file.bytes, { flag: 'wx', mode: 0o600 })
    paths.push(path)
  }
  return paths
}
