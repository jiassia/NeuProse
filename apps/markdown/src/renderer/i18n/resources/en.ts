import type zh from './zh'

export default {
  check: "Check resources",
  missing: "Missing file",
  unchecked: "Unchecked",
  missingAnchor: "Heading anchor not found",
  diagramError: "Diagram rendering failed",
  checked: "Checked",
  partial: "Only part of the document was checked",
  busy: "Checking…",
} satisfies Record<keyof typeof zh, string>
