const { parseProductVersion } = require('../../../packages/electron-utils/src/product-version.mjs')

/**
 * The tag names the machine payload; the release title describes its public family.
 * Check any explicit local tag and every available CI tag ref, not whichever wins.
 */
function desktopReleaseConfig(version, env = {}, effective = {}) {
  const product = parseProductVersion(version)
  if (effective.version !== undefined && effective.version !== product.version)
    throw new Error(`Desktop packaging version ${effective.version} does not match apps/shell/package.json ${product.version}.`)
  if (effective.releaseName !== undefined && effective.releaseName !== effective.expectedReleaseName)
    throw new Error(`Desktop release title must be ${effective.expectedReleaseName}; its machine tag is ${product.releaseTag}.`)
  for (const publishers of [effective.publish, effective.platformPublish]) {
    for (const publisher of (Array.isArray(publishers) ? publishers : [publishers])) {
      if (publisher?.provider === 'github' && publisher.vPrefixedTagName === false)
        throw new Error(`GitHub machine releases must use ${product.releaseTag}, not an unprefixed tag.`)
    }
  }
  const tags = []
  if (env.NEUPROSE_RELEASE_TAG) tags.push(['NEUPROSE_RELEASE_TAG', env.NEUPROSE_RELEASE_TAG])
  if (env.GITHUB_REF_TYPE === 'tag') {
    if (!env.GITHUB_REF_NAME) throw new Error('Missing GITHUB_REF_NAME for a desktop tag build.')
    tags.push(['GITHUB_REF_NAME', env.GITHUB_REF_NAME])
  }
  if (env.GITHUB_REF?.startsWith('refs/tags/')) tags.push(['GITHUB_REF', env.GITHUB_REF.slice('refs/tags/'.length)])
  for (const [field, tag] of tags) {
    if (tag !== product.releaseTag) throw new Error(`${field} ${tag} does not match the desktop version: expected ${product.releaseTag}.`)
  }
  return product
}
module.exports = { desktopReleaseConfig }
