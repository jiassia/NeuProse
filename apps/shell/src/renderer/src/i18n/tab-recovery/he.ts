import type zh from './zh'

const labels = {
  crashed: "העורך בכרטיסייה זו נעצר באופן בלתי צפוי",
  loadFailed: "טעינת הכרטיסייה נכשלה",
  stalled: "טעינת הכרטיסייה נמשכת זמן רב מהרגיל",
  hint: "טעינה מחדש בדרך כלל פותרת זאת.",
  stalledHint: "אפשר להמשיך לחכות או לטעון מחדש.",
  reload: "טעינה מחדש",
  close: "סגירת הכרטיסייה",
} satisfies Record<keyof typeof zh, string>

export default labels
