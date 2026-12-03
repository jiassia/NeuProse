import { LAZY_MEDIA_SCHEME } from '@neuprose/docx-engine/lazy-media'

export async function inlineLazyMediaInHtml(
  html: string,
  read: (url: string) => Promise<{ body: Uint8Array; mime: string } | null>,
): Promise<string> {

  const re = new RegExp(`${LAZY_MEDIA_SCHEME}://[^"\\s<>]+`, 'g')
  const urls = [...new Set(html.match(re) ?? [])]
  if (urls.length === 0) return html
  const dataUrls = new Map<string, string>()
  for (const url of urls) {
    const media = await read(url)
    if (media) {
      dataUrls.set(url, `data:${media.mime};base64,${Buffer.from(media.body).toString('base64')}`)
    }
  }
  return html.replace(re, (url) => dataUrls.get(url) ?? url)
}
