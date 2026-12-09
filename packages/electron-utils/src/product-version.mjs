// Pure (no Node APIs), so UI and release tooling can share the same rules.
const stable = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/u

function stableParts(version) {
  const match = typeof version === 'string' ? stable.exec(version) : null
  if (!match || match[0] !== version) return null
  const parts = match.slice(1).map(Number)
  return parts.every(Number.isSafeInteger) ? parts : null
}

/** Display a stable zero patch without .0. Do not use for update comparison. */
export function formatPublicProductVersion(version) {
  const parts = stableParts(version)
  return parts?.[2] === 0 ? parts.slice(0, 2).join('.') : version
}

function requireStableParts(version) {
  const parts = stableParts(version)
  if (!parts) {
    throw new Error('Product version must be stable major.minor.patch SemVer without leading zeroes or unsafe numeric components.')
  }
  return parts
}

/** Machine product versions use stable three-component SemVer. */
export function parseProductVersion(version) {
  requireStableParts(version)
  return { version, publicVersion: formatPublicProductVersion(version), releaseTag: 'v' + version }
}

/** Compare complete stable versions as numeric tuples, never decimals or labels. */
export function compareProductVersions(left, right) {
  const a = requireStableParts(left), b = requireStableParts(right)
  for (let i = 0; i < 3; i++) {
    if (a[i] !== b[i]) return a[i] < b[i] ? -1 : 1
  }
  return 0
}
