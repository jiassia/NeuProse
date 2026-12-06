import type zh from './zh'

const labels = {
  crashed: "ตัวแก้ไขในแท็บนี้หยุดทำงานโดยไม่คาดคิด",
  loadFailed: "โหลดแท็บนี้ไม่สำเร็จ",
  stalled: "แท็บนี้โหลดนานกว่าปกติ",
  hint: "การโหลดใหม่มักแก้ปัญหานี้ได้",
  stalledHint: "รอต่อหรือโหลดใหม่ก็ได้",
  reload: "โหลดใหม่",
  close: "ปิดแท็บ",
} satisfies Record<keyof typeof zh, string>

export default labels
