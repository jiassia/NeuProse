const DISK_FIELD_TYPE = 'Field'

const SESSION_FIELD_TYPE = 'ReferenceMark'

const FIELD_TYPE_PREF_RE =
  /(<pref\s+name="fieldType"\s*>\s*<value>)([^<]*)(<\/value>)|(<pref\s+name="fieldType"\s+value=")([^"]*)(")/g

function remap(data: string, map: (value: string) => string): string {
  return data.replace(
    FIELD_TYPE_PREF_RE,
    (match, open, element, close, attrOpen, attr, attrClose) => {
      if (attrOpen !== undefined) return `${attrOpen}${map(attr)}${attrClose}`
      return `${open}${map(element)}${close}`
    },
  )
}

export function fieldTypeForDisk(data: string): string {
  return remap(data, (value) => (value === DISK_FIELD_TYPE ? value : DISK_FIELD_TYPE))
}

export function fieldTypeForSession(data: string): string {
  return remap(data, (value) => (value === DISK_FIELD_TYPE ? SESSION_FIELD_TYPE : value))
}
