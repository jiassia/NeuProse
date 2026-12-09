export interface ProductVersion {
  version: string
  publicVersion: string
  releaseTag: string
}
/** Display a stable release with zero patch as major.minor. Never use for machine comparison. */
export declare function formatPublicProductVersion(version: string): string
export declare function parseProductVersion(version: unknown): ProductVersion
export declare function compareProductVersions(left: string, right: string): -1 | 0 | 1
