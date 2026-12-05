import type zh from './zh'

export default {
  check: "בדיקת משאבים",
  missing: "הקובץ חסר",
  unchecked: "טרם נבדק",
  missingAnchor: "עוגן הכותרת לא נמצא",
  diagramError: "הצגת התרשים נכשלה",
  checked: "נבדקו",
  partial: "רק חלק מהמסמך נבדק",
  busy: "הבדיקה מתבצעת…",
} satisfies Record<keyof typeof zh, string>
