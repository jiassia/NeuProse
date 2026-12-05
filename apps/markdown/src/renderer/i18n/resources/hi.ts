import type zh from './zh'

export default {
  check: "संसाधन जाँचें",
  missing: "फ़ाइल नहीं मिली",
  unchecked: "जाँचा नहीं गया",
  missingAnchor: "शीर्षक का एंकर नहीं मिला",
  diagramError: "आरेख दिखाने में विफल",
  checked: "जाँचे गए",
  partial: "दस्तावेज़ का कुछ हिस्सा जाँचा गया",
  busy: "जाँच जारी है…",
} satisfies Record<keyof typeof zh, string>
