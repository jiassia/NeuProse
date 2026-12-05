import type zh from './zh'

const labels = {
  heading: "משוב על פרסומים שלך",
  description: "התגובות מגיעות מהפרסום שנבחר בחשבון שבבעלותו מפתח הגישה. אפשר לצרף אותן לטיוטה כמקור עזר.",
  list: "קריאת הפרסומים שלי",
  comments: "קריאת תגובות",
  clear: "ביטול גישה",
  partial: "הפלטפורמה לא סיפקה דף המשך זמין.",
  emptyWorks: "לא נמצאו פרסומים מתאימים.",
  emptyComments: "דף זה אינו כולל תגובות.",
} satisfies Record<keyof typeof zh, string>

export default labels
