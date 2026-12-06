import type zh from './zh'

const labels = {
  section: "ידע חיצוני",
  enable: "הפעלת Zhihu",
  keyLink: "קבלת מפתח גישה",
  docsLink: "תיעוד רשמי",
  testHint: "בדיקת המכסה בחינם. חיפושים ובקשות אחרות עשויים להיות כרוכים בתשלום.",
  draftTest: "בדיקת המפתח שהוזן",
  savedTest: "בדיקת המפתח השמור",
  sessionStorage: "להפעלה זו בלבד. לאחר הפעלה מחדש יש להזין את המפתח שוב.",
  systemStorage: "מוצפן על ידי המערכת",
  refreshQuota: "רענון מכסה",
  quota: "מכסה יומית חינמית",
  unknown: "לא ידוע",
  off: "מושבת",
  pending: "לא מאומת",
  connected: "מחובר",
  unavailable: "לא זמין",
  restricted: "אין הרשאה",
  exhausted: "המכסה נוצלה",
  unsupported: "לא קיים בגרסה זו",
  clockHint: "יש לבדוק את מפתח הגישה ואת שעון המערכת.",
  search: "חיפוש ב-Zhihu",
  answers: "קטעי תשובות",
  questions: "שאלות לפי נושא",
  webSearch: "חיפוש באינטרנט",
  hotList: "מגמות ב-Zhihu",
  creator: "התוכן והתגובות שלי",
  zhida: "Zhihu Zhida",
  connection: "מצב החיבור",
} satisfies Record<keyof typeof zh, string>

export default labels
