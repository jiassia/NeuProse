export function exactAliases(entries: Record<string, string>) {
  return Object.entries(entries).map(([specifier, replacement]) => ({
    find: new RegExp(`^${specifier.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`),
    replacement,
  }))
}
