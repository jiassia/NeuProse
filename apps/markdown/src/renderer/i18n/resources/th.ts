import type zh from './zh'

export default {
  check: "ตรวจสอบทรัพยากร",
  missing: "ไม่พบไฟล์",
  unchecked: "ยังไม่ได้ตรวจสอบ",
  missingAnchor: "ไม่พบจุดยึดหัวข้อ",
  diagramError: "แสดงแผนภาพไม่สำเร็จ",
  checked: "ตรวจสอบแล้ว",
  partial: "ตรวจสอบเพียงบางส่วน",
  busy: "กำลังตรวจสอบ…",
} satisfies Record<keyof typeof zh, string>
